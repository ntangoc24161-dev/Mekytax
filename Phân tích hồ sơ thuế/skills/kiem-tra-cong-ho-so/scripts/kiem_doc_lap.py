"""Kiểm tra độc lập bộ kết quả trước khi giao (bước 7 của workflow). Chỉ đọc; không sửa số.

    python kiem_doc_lap.py <cau_hinh_ho_so.json>

Làm năm việc rồi ghi một báo cáo vào `_kiem/Kiem_doc_lap_<MST>_<thời điểm>.xlsx`:
1. Chạy cổng kiểm (kiem.py) với bản KQ hiện hành (số `_vN` lớn nhất), kể cả khi `tep_ket_qua` trong cấu hình đã cũ.
2. Tính lại từ TỆP GỐC bằng đường đọc riêng: chỉ tiêu tờ khai bản nộp cuối (bộ đọc XML của so_lan_nop.py, không
   dùng engine của người lập), HĐĐT theo quý và năm, và chênh lệch giữa các cặp cùng bản chất.
3. Lấy 10 phát hiện điểm cao nhất của KQ3, dò từng số tiền trong dòng với các số tính lại. Khớp thì ghi nguồn khớp;
   không tìm thấy cách kiểm thì ghi CHƯA KIỂM ĐƯỢC kèm chứng cứ cần dò tay. Không bao giờ ghi Khớp khi chưa dò được.
4. Bóc tách: tổng sheet cấu thành so bảng B, C của sheet bóc tách; một chứng từ không được nằm ở hai mức.
5. Bản gửi công ty: tìm cụm từ nội bộ (kiem_ban_gui.py).
Kết luận: KHÔNG GIAO (có LỖI), GIAO KÈM LƯU Ý (có cảnh báo hoặc phát hiện chưa kiểm được), ĐƯỢC GIAO.
Thoát mã 1 khi KHÔNG GIAO.
"""
import datetime as dt
import re
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

D = Path(__file__).resolve().parent
sys.path[:0] = [str(D), str(D.parents[1] / "giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts"),
                str(D.parents[1] / "phan-tich-ho-so-thue/scripts")]
import kiem as K  # noqa: E402
import kiem_ban_gui  # noqa: E402
import so_lan_nop as SL  # noqa: E402
import thu_vien as tv  # noqa: E402

RV = re.compile(r"_v(\d+)(?=\.xlsx$)")
KHOA_KQ = {"kq1_1": "KQ1.1_", "kq1_2": "KQ1.2_", "kq1_3": "KQ1.3_", "kq2_1": "KQ2.1_", "kq2_2": "KQ2.2_",
           "kq3": "Ket_luan_danh_gia_", "kq3_dau_hieu": "Danh_gia_Dau_hieu_", "kq3_giai_trinh": "NNT_Giai_trinh_Chi_tiet_"}
CAP = [("HĐĐT bán ra, tiền chưa thuế", "GTGT [34]"), ("HĐĐT bán ra, tiền thuế", "GTGT [35]"),
       ("HĐĐT mua vào, tiền chưa thuế", "GTGT [23]"), ("HĐĐT mua vào, tiền thuế", "GTGT [24]"),
       ("BCTC [01] doanh thu", "GTGT [34]"), ("BCTC [01] doanh thu", "HĐĐT bán ra, tiền chưa thuế"),
       ("BCTC [11] giá vốn", "TNDN PL 03-1A [13] giá vốn"), ("BCTC [50] lợi nhuận trước thuế", "TNDN [A1]")]


def vn(v):
    return f"{v:,.0f}".replace(",", ".")


def hien_hanh(kq, chua):
    ds = [p for p in kq.glob("*.xlsx") if chua in p.name and not p.name.startswith("~$")]
    return max(ds, key=lambda p: (int(RV.search(p.name)[1]) if RV.search(p.name) else 0, p.stat().st_mtime), default=None)


def so_trong(v):
    """Các số tiền trong một ô (số hoặc chữ có số kiểu 1.234.567)."""
    if isinstance(v, (int, float)):
        return [float(v)]
    if not isinstance(v, str):
        return []
    ra = []
    for m in re.findall(r"-?\d{1,3}(?:[.,]\d{3})+|-?\d{7,}", v):
        ra.append(float(re.sub(r"[.,]", "", m)))
    return ra


class DocLap:
    def __init__(self, cfg_path):
        self.k = K.Kiem(cfg_path)
        self.cfg, self.kq = self.k.cfg, self.k.kq
        self.ky = self.k.ky
        self.loi, self.canh = [], []

    # ---------------------------------------------------------- 1. cổng kiểm
    def cong(self):
        tep = dict(self.cfg.get("tep_ket_qua", {}))
        for key, chua in KHOA_KQ.items():
            p = hien_hanh(self.kq, chua)
            if p:
                tep[key] = p.name
        self.k.cfg["tep_ket_qua"] = tep
        self.tep = tep
        rows = self.k.chay()
        for c, m, nd, ct in rows:
            if m == K.LOI and ((c == "C05" and nd.endswith("lệch")) or (c == "C07" and "tồn kho" in nd)):
                # nguồn mâu thuẫn nhau (bảng chi tiết so sổ cái, BCTC): là phát hiện về dữ liệu, không phải lỗi của KQ
                self.canh.append(f"{c}: {nd} ({ct}). Nguồn mâu thuẫn: KQ phải nêu, nếu chưa thì bổ sung")
            elif m == K.LOI:
                self.loi.append(f"{c}: {nd}")
            elif m == K.CANH:
                self.canh.append(f"{c}: {nd}")
        return rows

    # ---------------------------------------------------------- 2. số tính lại từ gốc
    def so_goc(self):
        so = {}  # (nhãn, kỳ) -> giá trị
        lan = defaultdict(list)
        for p in SL.tim_tep(self.k.goc, self.cfg):
            x = SL.doc(p)
            if x and (not x["mst"] or x["mst"][:10] == self.cfg["mst"][:10]):
                lan[(x["loai"], x["ky"])].append(x)
        ma = {"GTGT": [("Tờ khai/23", "GTGT [23]"), ("Tờ khai/24", "GTGT [24]"), ("Tờ khai/25", "GTGT [25]"),
                       ("Tờ khai/34", "GTGT [34]"), ("Tờ khai/35", "GTGT [35]"), ("Tờ khai/40", "GTGT [40]")],
              "TNDN": [("Tờ khai/A1", "TNDN [A1]"), ("Tờ khai/C4", "TNDN [C4]"), ("Tờ khai/C9", "TNDN [C9]"),
                       ("PL 03-1A/04", "TNDN PL 03-1A [04] doanh thu"), ("PL 03-1A/13", "TNDN PL 03-1A [13] giá vốn")],
              "BCTC": [("KQKD năm nay/01", "BCTC [01] doanh thu"), ("KQKD năm nay/10", "BCTC [10] doanh thu thuần"),
                       ("KQKD năm nay/11", "BCTC [11] giá vốn"), ("KQKD năm nay/24", "BCTC [24] chi phí QLKD"),
                       ("KQKD năm nay/50", "BCTC [50] lợi nhuận trước thuế")]}
        for (loai, ky), ds in lan.items():
            if loai not in ma:
                continue
            cuoi = sorted(ds, key=lambda x: (x["ngay"] or dt.date.min, x["so_lan"], x["lan"] != "C", x["tep"]))[-1]
            y = int(re.findall(r"\d{4}", ky)[-1])
            if y not in self.ky:
                continue
            for k, nhan in ma[loai]:
                v = cuoi["ct"].get(k)
                if v is None:
                    continue
                so[(nhan, ky)] = v
                if loai == "GTGT":
                    so[(nhan, str(y))] = so.get((nhan, str(y)), 0) + v
        for ban, ten in ((False, "mua vào"), (True, "bán ra")):
            p = self.k.tep("hddt_ban" if ban else "hddt_mua")
            if not p:
                continue
            try:
                inv, _ = tv.doc_hddt(p, self.ky, ban)
            except Exception as e:  # nguồn đọc không được thì để trống, không đoán
                self.canh.append(f"Không đọc được HĐĐT {ten}: {e}")
                continue
            for x in inv:
                for ky in (str(x["ngay"].year), f"Q{(x['ngay'].month - 1) // 3 + 1}/{x['ngay'].year}"):
                    for f, nhan in (("gt", "tiền chưa thuế"), ("thue", "tiền thuế")):
                        k = (f"HĐĐT {ten}, {nhan}", ky)
                        so[k] = so.get(k, 0) + (x[f] or 0)
        cac_ky = {k for _, k in so}
        for a, b in CAP:
            for ky in cac_ky:
                if (a, ky) in so and (b, ky) in so:
                    so[(f"{a} trừ {b}", ky)] = so[(a, ky)] - so[(b, ky)]
        self.so = so
        return so

    def tim_khop(self, v):
        nguong = max(1000.0, abs(v) * 1e-6)
        return [f"{n} kỳ {k}: {vn(x)}" for (n, k), x in self.so.items() if abs(abs(x) - abs(v)) <= nguong]

    # ---------------------------------------------------------- 3. phát hiện điểm cao
    def phat_hien(self, n=10):
        p = self.kq / self.tep.get("kq3", "")
        if not p.is_file():
            self.loi.append("Không thấy KQ3 kết luận")
            return []
        ws = openpyxl.load_workbook(p, read_only=True, data_only=True)["KQ3"]
        rows = list(ws.iter_rows(values_only=True))
        h = next(i for i, r in enumerate(rows[:20]) if "Mã quy tắc" in r)
        c = {v: i for i, v in enumerate(rows[h]) if v}
        g = lambda r, ten: r[c[ten]] if ten in c and c[ten] < len(r) else None
        ds = [r for r in rows[h + 1:] if g(r, "Mã quy tắc") and g(r, "Kết quả") == "Có phát hiện"]
        ds.sort(key=lambda r: (-(g(r, "Điểm") or 0) if isinstance(g(r, "Điểm"), (int, float)) else 0,
                               -(g(r, "Số tiền liên quan (đồng)") or 0) if isinstance(g(r, "Số tiền liên quan (đồng)"), (int, float)) else 0))
        ra = []
        for r in ds[:n]:
            so_kq = []
            for ten in ("Giá trị A", "Giá trị B", "Giá trị đo", "Số tiền liên quan (đồng)"):
                so_kq += [(ten, x) for x in so_trong(g(r, ten)) if abs(x) >= 1_000_000]
            khop = [(ten, x, m) for ten, x in so_kq for m in self.tim_khop(x)[:2]]
            if khop:
                tt = "Khớp nguồn"
                ghi = "; ".join(f"{t} {vn(x)} = {m}" for t, x, m in khop[:3])
            else:
                tt = "CHƯA KIỂM ĐƯỢC"
                ghi = ("Không có số tiền để dò" if not so_kq else "Số không trùng chỉ tiêu nào tính lại được") + \
                      f". Dò tay: {g(r, 'Tham chiếu chứng cứ') or g(r, 'Nguồn') or ''} {g(r, 'Chứng từ cần xem') or ''}".strip()
            ra.append((g(r, "Mã quy tắc"), str(g(r, "Tên quy tắc") or "")[:80], g(r, "Kỳ"), g(r, "Mức rủi ro"), g(r, "Điểm"),
                       g(r, "Số tiền liên quan (đồng)"), tt, ghi))
        return ra

    # ---------------------------------------------------------- 4. bóc tách
    def boc_tach(self):
        p = self.kq / self.tep.get("kq3", "")
        if not p.is_file():
            return []
        wb = openpyxl.load_workbook(p, data_only=True)
        if "Boc_tach_TNDN" not in wb.sheetnames or "Boc_tach_Cau_thanh" not in wb.sheetnames:
            return [("Bóc tách", "BỎ QUA", "KQ3 chưa có hai sheet bóc tách")]
        a, ct = wb["Boc_tach_TNDN"], wb["Boc_tach_Cau_thanh"]
        n = len(self.ky)
        tong = [r for r in range(1, 120) if a.cell(r, 1).value == "Tổng chi phí"]
        if len(tong) < 2:
            return [("Bóc tách", K.LOI, "Không thấy hai dòng 'Tổng chi phí' (bảng B, C)")]
        lay = lambda r: [sum((a.cell(r, 2 + i * n + j).value or 0) for i in range(3)) for j in range(n)]
        bB, bC = lay(tong[0]), lay(tong[1])
        hd = next(r for r in ct.iter_rows(min_row=1, max_row=15, values_only=True) if r and r[0] == "Mục / Nhóm")
        cg = [i for i, v in enumerate(hd) if str(v or "").startswith("Giá trị ")]
        cc = [i for i, v in enumerate(hd) if str(v or "").startswith("Vào CP ")]
        tG, tC = [0.0] * n, [0.0] * n
        for r in ct.iter_rows(values_only=True):
            # XDCB dở dang (chưa vào chi phí) không có dòng ở bảng B, C của sheet bóc tách: không cộng vào phép so
            if str(r[0] or "").startswith("TỔNG ") and not str(r[0]).startswith("TỔNG XDCB"):
                tG = [x + (r[i] or 0) for x, i in zip(tG, cg)]
                tC = [x + (r[i] or 0) for x, i in zip(tC, cc)]
        ra = []
        for ten, x, y in (("Giá trị (bảng B)", bB, tG), ("Vào chi phí (bảng C)", bC, tC)):
            lech = [f"{yy}: {vn(u)} / {vn(v)}" for yy, u, v in zip(self.ky, x, y) if abs(u - v) > 1000]
            ra.append(("Cấu thành so bóc tách", K.LOI if lech else K.DAT, f"{ten}: " + ("; ".join(lech) if lech else "khớp từng năm")))
            if lech:
                self.loi.append(f"Bóc tách lệch cấu thành: {ten}")
        rows = list(a.iter_rows(values_only=True))
        h = next((i for i, r in enumerate(rows) if r and r[0] == "Mức" and "Nhóm cần đối chiếu" in r), None)
        if h is not None:
            c = {v: i for i, v in enumerate(rows[h]) if v}
            muc = defaultdict(set)
            for r in rows[h + 1:]:
                if not r[0]:
                    continue
                k = tuple(r[c[x]] for x in ("Chứng từ", "Năm", "Số hóa đơn", "MST", "Mục", "Giá trị chưa thuế") if x in c)
                muc[k].add(r[0])
            hai = [k for k, s in muc.items() if len(s) > 1]
            ra.append(("Chứng từ ở hai mức", K.LOI if hai else K.DAT, f"{len(hai)} chứng từ" + (": " + "; ".join(map(str, hai[:5])) if hai else "")))
            if hai:
                self.loi.append(f"{len(hai)} chứng từ nằm ở hai mức trong bóc tách")
        return ra

    # ---------------------------------------------------------- 5. bản gửi
    def ban_gui(self):
        ds = sorted(self.kq.glob("*Gui_NNT*.xlsx"), key=lambda p: p.stat().st_mtime)
        ds = [p for p in ds if not p.name.startswith("~$")]
        if not ds:
            return None, []
        ra = kiem_ban_gui.tim(openpyxl.load_workbook(ds[-1], data_only=True))
        if ra:
            self.canh.append(f"Bản gửi: {len(ra)} chỗ có cụm từ nội bộ cần đọc lại")
        return ds[-1], ra

    # ---------------------------------------------------------- chạy và ghi
    def chay(self):
        cong = self.cong()
        self.so_goc()
        ph = self.phat_hien()
        bt = self.boc_tach()
        bg_tep, bg = self.ban_gui()
        chua = sum(1 for r in ph if r[6] != "Khớp nguồn")
        if self.loi:
            kl = "KHÔNG GIAO"
        elif self.canh or chua:
            kl = "GIAO KÈM LƯU Ý"
        else:
            kl = "ĐƯỢC GIAO"
        return dict(cong=cong, ph=ph, bt=bt, bg_tep=bg_tep, bg=bg, kl=kl, chua=chua)

    def xuat(self, r):
        f, fd = Font(name="Times New Roman", size=10), Font(name="Times New Roman", size=10, bold=True)
        mau = {K.LOI: "F4B6B6", K.CANH: "FFE699", K.DAT: "E2EFDA", K.BO: "D9D9D9", "CHƯA KIỂM ĐƯỢC": "FFE699", "Khớp nguồn": "E2EFDA"}
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ket_luan"
        ws.append([f"KIỂM TRA ĐỘC LẬP - {self.cfg.get('ten', '')} - MST {self.cfg['mst']} - {dt.datetime.now():%d/%m/%Y %H:%M}"])
        ws.append(["Kết luận", r["kl"]])
        ws.append(["Bộ kết quả đã kiểm", ", ".join(sorted(set(self.tep.values())))])
        ws.append(["Phát hiện điểm cao chưa kiểm được", f"{r['chua']}/{len(r['ph'])}: cán bộ dò tay theo cột ghi chú ở sheet Phat_hien_diem_cao"])
        ws.append(["Giới hạn", "Số HĐĐT dùng chung bộ đọc thu_vien với người lập; tờ khai đọc bằng bộ đọc riêng. "
                   "Khớp nguồn nghĩa là số trong KQ trùng một chỉ tiêu tính lại, chưa chứng minh kết luận đúng. "
                   "Chưa có cổng cho TNCN, tiền mặt, giá thành, trạng thái người bán: vẫn phải kiểm tay."])
        ws.append([])
        ws.append(["LỖI (không được giao)"])
        for x in self.loi:
            ws.append(["", x])
        ws.append(["CẢNH BÁO (cán bộ xem rồi quyết)"])
        for x in self.canh:
            ws.append(["", x])
        bang = [("Cong_kiem", ["Cổng", "Mức", "Nội dung", "Chi tiết"], r["cong"], 1, (8, 12, 80, 100)),
                ("Phat_hien_diem_cao", ["Mã quy tắc", "Tên", "Kỳ", "Mức rủi ro", "Điểm", "Số tiền liên quan", "Kiểm lại", "Ghi chú, cách dò"],
                 r["ph"], 6, (10, 40, 12, 12, 8, 16, 16, 100)),
                ("Boc_tach", ["Nội dung", "Mức", "Chi tiết"], r["bt"], 1, (26, 12, 110)),
                ("Ban_gui", ["Sheet", "Ô", "Loại", "Cụm từ", "Nội dung"], r["bg"], None, (20, 8, 20, 18, 100)),
                ("So_tinh_lai", ["Chỉ tiêu", "Kỳ", "Giá trị"], sorted((n, k, v) for (n, k), v in self.so.items()), None, (50, 12, 18))]
        for ten, dau, dong, cot_mau, rong in bang:
            w = wb.create_sheet(ten)
            w.append(dau)
            for x in dong:
                w.append(list(x))
                if cot_mau is not None and x[cot_mau] in mau:
                    w.cell(w.max_row, cot_mau + 1).fill = PatternFill("solid", fgColor=mau[x[cot_mau]])
            if ten == "Ban_gui":
                w.append([f"Tệp: {r['bg_tep'].name if r['bg_tep'] else 'không có bản gửi'}"])
            for i, c in enumerate(rong, 1):
                w.column_dimensions[get_column_letter(i)].width = c
            w.freeze_panes = "A2"
        for w in wb.worksheets:
            for row in w.iter_rows():
                for c in row:
                    c.font = f
                    c.alignment = Alignment(wrap_text=True, vertical="top")
                    if isinstance(c.value, float):
                        c.number_format = "#,##0"
            for c in w[1]:
                c.font = fd
        ws.column_dimensions["A"].width = 34
        ws.column_dimensions["B"].width = 120
        ws["B2"].font = Font(name="Times New Roman", size=12, bold=True, color="C00000" if r["kl"] == "KHÔNG GIAO" else "000000")
        out = self.kq / "_kiem"
        out.mkdir(exist_ok=True)
        p = out / f"Kiem_doc_lap_{self.cfg['mst']}_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"
        wb.save(p)
        return p


def main(argv):
    if len(argv) < 2:
        raise SystemExit(__doc__)
    d = DocLap(argv[1])
    r = d.chay()
    print("KẾT LUẬN:", r["kl"])
    for x in d.loi:
        print("LỖI |", x)
    for x in d.canh:
        print("CẢNH BÁO |", x)
    print("Phát hiện điểm cao:")
    for x in r["ph"]:
        print(f" {x[0]} | {x[6]} | {str(x[7])[:150]}")
    for x in r["bt"]:
        print(" bóc tách |", x[1], "|", x[2][:150])
    print(" bản gửi:", f"{len(r['bg'])} chỗ cần đọc lại" if r["bg"] else "không thấy cụm từ nội bộ")
    print("Báo cáo:", d.xuat(r))
    return 1 if r["kl"] == "KHÔNG GIAO" else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv))
