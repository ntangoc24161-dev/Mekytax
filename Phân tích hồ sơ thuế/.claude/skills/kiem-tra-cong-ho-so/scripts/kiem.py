"""Cổng kiểm hồ sơ thuế. Chỉ đọc nguồn và kết quả; ghi một tệp báo cáo.

    python kiem.py <cau_hinh_ho_so.json>              chạy các cổng, thoát mã 1 nếu có LỖI
    python kiem.py <cau_hinh_ho_so.json> --chot-chuan  lưu số KQ3 hiện hành làm chuẩn vàng

Mức: ĐẠT; CẢNH BÁO (cán bộ xem rồi quyết); LỖI (không được giao); BỎ QUA (thiếu nguồn).
"""
import datetime as dt
import json
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

import thu_vien as tv

DAT, CANH, LOI, BO = "ĐẠT", "CẢNH BÁO", "LỖI", "BỎ QUA"
MA_LOI = ("#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")


def vn(v):
    return f"{v:,.0f}".replace(",", ".")


class Kiem:
    def __init__(self, cfg_path):
        self.path = Path(cfg_path).resolve()
        self.cfg = json.loads(self.path.read_text(encoding="utf-8"))
        self.goc = Path(self.cfg["thu_muc_ho_so"])
        kq = Path(self.cfg.get("thu_muc_ket_qua", "."))
        self.kq = kq if kq.is_absolute() else (self.path.parent / kq).resolve()
        self.ky = [int(y) for y in self.cfg["ky"]]
        self.nguon = self.cfg["nguon"]
        self.rows = []
        self.cache = {}

    def ghi(self, cong, muc, noi_dung, chi_tiet=""):
        self.rows.append((cong, muc, noi_dung, chi_tiet))

    def tep(self, key, nam=None, nhieu=False):
        mau = self.nguon.get(key)
        if isinstance(mau, dict):
            mau = mau.get(str(nam))
        if not mau:
            return [] if nhieu else None
        return tv.tim(self.goc, mau.replace("{nam}", str(nam or "")), nhieu)

    def doc(self, key, fn):
        if key not in self.cache:
            self.cache[key] = fn()
        return self.cache[key]

    # ------------------------------------------------------------ nguồn
    def hddt(self, ban=False):
        key = "hddt_ban" if ban else "hddt_mua"
        p = self.tep(key)
        return self.doc(key, lambda: tv.doc_hddt(p, self.ky, ban) if p else None)

    def bang_ke(self, ban=False):
        ps = self.tep("bang_ke", nhieu=True)
        return self.doc(f"bk{ban}", lambda: tv.doc_bang_ke(ps, self.ky, ban) if ps else None)

    def so_cai(self, y):
        p = self.tep("so_cai", y)
        return self.doc(f"sc{y}", lambda: tv.doc_so_cai(p) if p else None)

    # ------------------------------------------------------------ cổng
    def c01_hddt(self):
        for ban, ten in ((False, "mua vào"), (True, "bán ra")):
            data = self.hddt(ban)
            if data is None:
                self.ghi("C01", BO, f"HĐĐT {ten}: không thấy tệp")
                continue
            inv, loai = data
            khoa = defaultdict(int)
            for x in inv:
                # tệp không có cột ký hiệu: số hóa đơn đánh lại mỗi năm, nên lấy năm thay ký hiệu
                khoa[(x["kh"] or x["ngay"].year, x["so"], x["mst"] if not ban else "")] += 1
            trung = [k for k, n in khoa.items() if n > 1]
            self.ghi("C01", LOI if trung else DAT, f"HĐĐT {ten}: {len(inv)} hóa đơn tính vào tổng, loại {loai} (thay thế, hủy)",
                     f"Trùng ký hiệu + số: {trung[:5]}" if trung else "")
            lay_tt = [x for x in inv if x["co"] == "lấy tổng thanh toán"]
            rong = [x for x in inv if x["co"] == "không có giá trị"]
            if lay_tt or rong:
                self.ghi("C02", CANH, f"HĐĐT {ten}: {len(lay_tt)} hóa đơn lấy tổng thanh toán ({vn(sum(x['gt'] for x in lay_tt))}), "
                                      f"{len(rong)} hóa đơn không có giá trị", "; ".join(f"số {x['so']} MST {x['mst']}" for x in rong[:8]))
            else:
                self.ghi("C02", DAT, f"HĐĐT {ten}: hóa đơn nào cũng có giá chưa thuế")

    def c03_to_khai(self):
        ps = self.tep("to_khai_xml", nhieu=True)
        tk = tv.doc_to_khai_gtgt(ps) if ps else {}
        thieu = [f"Q{q}/{y}" for y in self.ky for q in range(1, 5) if (y, q) not in tk]
        if not tk or thieu:
            self.ghi("C03", BO if not tk else CANH, "Tờ khai GTGT theo quý chưa đủ", ", ".join(thieu))
        for ban, chi_tieu, ten in ((True, "ct34", "bán ra so [34]"), (False, "ct23", "mua vào so [23]")):
            data = self.hddt(ban)
            if data is None or not tk:
                continue
            tong = defaultdict(float)
            for x in data[0]:
                tong[(x["ngay"].year, (x["ngay"].month - 1) // 3 + 1)] += x["gt"]
            lech = {k: tong[k] - tv.so_tien(v.get(chi_tieu)) for k, v in sorted(tk.items()) if k[0] in self.ky}
            lech = {k: v for k, v in lech.items() if abs(v) > 1000}
            self.ghi("C03", CANH if lech else DAT, f"HĐĐT {ten}: {len(lech)} quý chênh, tổng trị tuyệt đối {vn(sum(map(abs, lech.values())))}",
                     "; ".join(f"Q{q}/{y}: {vn(v)}" for (y, q), v in lech.items()))

    def c04_bang_ke(self):
        data, bk = self.hddt(False), self.bang_ke(False)
        if data is None or bk is None:
            self.ghi("C04", BO, "Thiếu HĐĐT mua hoặc bảng kê mua")
            return
        k = tv.ghep_hoa_don(data[0], bk)
        for a, b in (("chi_bang_ke", "chỉ có trên bảng kê"), ("chi_hddt", "chỉ có trên HĐĐT")):
            v = k[a]
            self.ghi("C04", CANH if v else DAT, f"{len(v)} dòng {b}, giá trị {vn(sum(abs(x['gt']) for x in v))}",
                     "; ".join(f"số {x['so']} ngày {x['ngay']:%d/%m/%Y}" for x in sorted(v, key=lambda r: -abs(r["gt"]))[:6]))
        nham = k["ghi_nham_so"]
        self.ghi("C04", CANH if nham else DAT, f"{len(nham)} hóa đơn bảng kê ghi nhầm số hoặc ngày (đừng tính là thiếu, đừng cộng hai lần)",
                 "; ".join(f"BK số {b_['so']} = HĐĐT số {h['so']} ({vn(h['gt'])})" for b_, h in nham[:8]))
        lt = k["lech_tien"]
        self.ghi("C04", CANH if lt else DAT, f"{len(lt)} hóa đơn cùng số, cùng MST nhưng lệch tiền",
                 f"Tổng trị tuyệt đối {vn(sum(abs(b_['gt'] - h['gt']) for b_, h in lt))}" if lt else "")

    def c05_cong_no(self):
        bi_danh = self.cfg.get("bi_danh", {})
        for tk, key, ban, ma_no, ma_co in (("131", "cong_no_131", True, "131", "312"), ("331", "cong_no_331", False, "132", "311")):
            truoc = None
            for y in self.ky:
                p = self.tep(key, y)
                if not p:
                    self.ghi("C05", BO, f"{y} TK {tk}: không có bảng tổng hợp công nợ")
                    truoc = None
                    continue
                ds, tong = tv.doc_cong_no(p, tk)
                cong = [sum(x["so"][i] for x in ds) for i in range(6)]
                if tong is None or any(abs(a - b) > 2 for a, b in zip(cong, tong)):
                    self.ghi("C05", LOI, f"{y} TK {tk}: cộng các dòng không khớp dòng tổng của bảng", f"cộng {list(map(vn, cong))}")
                loi = []
                sc = self.so_cai(y)
                if sc and sc.get(tk, {}).get("ck"):
                    a, b = sc[tk]["ck"]
                    if abs((cong[4] - cong[5]) - (a - b)) > 2:
                        loi.append(f"số thuần {vn(cong[4] - cong[5])} khác sổ cái {vn(a - b)}")
                b_path = self.tep("bctc", y)
                if b_path:
                    bs = tv.doc_bctc(b_path)
                    for ma, val in ((ma_no, cong[4]), (ma_co, cong[5])):
                        if ma in bs and abs(bs[ma] - val) > 2:
                            loi.append(f"BCTC [{ma}] {vn(bs[ma])} khác bảng công nợ {vn(val)}")
                if truoc:
                    lech = [x["ma"] for x in ds if x["ma"] in truoc and any(abs(truoc[x["ma"]][4 + i] - x["so"][i]) > 1 for i in (0, 1))]
                    if lech:
                        loi.append(f"{len(lech)} đối tượng số đầu năm khác số cuối năm trước: {lech[:5]}")
                self.ghi("C05", LOI if loi else DAT, f"{y} TK {tk}: {len(ds)} đối tượng, khớp sổ cái và BCTC" if not loi else f"{y} TK {tk}: lệch",
                         "; ".join(loi))
                data = self.hddt(ban)
                if data:
                    inv_y = [x for x in data[0] if x["ngay"].year == y]
                    khong = [x for x in ds if (x["so"][2] or x["so"][3] or x["so"][4] or x["so"][5])
                             and not tv.ghep_doi_tuong(x["ma"], x["ten"], inv_y, bi_danh)]
                    self.ghi("C06", CANH if khong else DAT, f"{y} TK {tk}: {len(khong)} đối tượng không ghép được hóa đơn trong năm",
                             "; ".join(f"{x['ma']} {x['ten'][:40]}" for x in khong[:10]))
                truoc = {x["ma"]: x["so"] for x in ds}

    def c07_kho(self):
        truoc = None
        for y in self.ky:
            p = self.tep("ton_kho", y)
            if not p:
                self.ghi("C07", BO, f"{y}: không có báo cáo tồn kho")
                truoc = None
                continue
            items, tong = tv.doc_ton_kho(p)
            cong = [sum(i["so"][k] for i in items) for k in range(8)]
            loi = []
            if tong and any(abs(cong[k] - tong[k]) > 2 for k in (1, 3, 5, 7)):
                loi.append("cộng mặt hàng khác dòng tổng")
            sai = sum(1 for i in items if abs(i["so"][0] + i["so"][2] - i["so"][4] - i["so"][6]) > 0.001
                      or abs(i["so"][1] + i["so"][3] - i["so"][5] - i["so"][7]) > 2)
            am = sum(1 for i in items if i["so"][6] < -0.001 or i["so"][7] < -1)
            if sai:
                loi.append(f"{sai} dòng không cân đối")
            sc = self.so_cai(y)
            tk = self.cfg.get("tk_kho", "152")
            if sc and sc.get(tk, {}).get("cs"):
                no, co = sc[tk]["cs"]
                for ten, a, b in (("nhập", cong[3], no), ("xuất", cong[5], co)):
                    if abs(a - b) > 2:
                        loi.append(f"{ten} kho {vn(a)} khác phát sinh TK {tk} {vn(b)}")
            cuoi, dau = defaultdict(float), defaultdict(float)
            for i in items:
                dau[i["ma"]] += i["so"][1]
                cuoi[i["ma"]] += i["so"][7]
            if truoc is not None:
                lech = [m for m in set(truoc) | set(dau) if abs(truoc.get(m, 0) - dau.get(m, 0)) > 2]
                if lech:
                    loi.append(f"{len(lech)} mã tồn đầu khác tồn cuối năm trước")
            truoc = dict(cuoi)
            self.ghi("C07", LOI if loi else DAT, f"{y} tồn kho: {len(items)} dòng" + (" khớp sổ cái" if not loi else ""), "; ".join(loi))
            if am:
                self.ghi("C07", CANH, f"{y}: {am} dòng tồn âm")

    def c08_so_mua(self):
        for y in self.ky:
            p = self.tep("so_mua", y)
            if not p:
                self.ghi("C08", BO, f"{y}: không có sổ chi tiết mua hàng")
                continue
            rows, tong = tv.doc_so_mua(p)
            cong = sum(r["gt"] for r in rows)
            if tong is None:
                self.ghi("C08", CANH, f"{y} sổ mua: {len(rows)} dòng, tệp không có dòng tổng để đối chiếu", f"cộng {vn(cong)}")
            else:
                self.ghi("C08", DAT if abs(cong - tong) <= 2 else LOI, f"{y} sổ mua: cộng {vn(cong)}, dòng tổng {vn(tong)}")

    def tep_kq(self, key):
        ten = self.cfg.get("tep_ket_qua", {}).get(key)
        return self.kq / ten if ten else None

    def c09_ket_qua(self):
        for key in self.cfg.get("tep_ket_qua", {}):
            p = self.tep_kq(key)
            if not p or not p.is_file():
                self.ghi("C09", LOI, f"Không thấy tệp kết quả '{key}'", str(p))
                continue
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            cong_thuc = openpyxl.load_workbook(p, read_only=True, data_only=False)
            loi, chua_tinh = [], 0
            for ws in wb.worksheets:
                for row, row_f in zip(ws.iter_rows(), cong_thuc[ws.title].iter_rows()):
                    for c, f in zip(row, row_f):
                        if isinstance(c.value, str) and c.value.strip() in MA_LOI:
                            loi.append(f"{ws.title}!{c.coordinate}")
                        elif c.value is None and isinstance(f.value, str) and f.value.startswith("="):
                            chua_tinh += 1
            self.ghi("C09", LOI if loi else DAT, f"{p.name}: {len(loi)} ô lỗi công thức", ", ".join(loi[:8]))
            if chua_tinh:
                self.ghi("C09", CANH, f"{p.name}: {chua_tinh} ô công thức chưa có giá trị lưu (mở Excel, tính lại, lưu) hoặc cố ý trả rỗng")

    def doc_kq3(self):
        p = self.tep_kq("kq3")
        if not p or not p.is_file():
            return None
        ws = openpyxl.load_workbook(p, read_only=True, data_only=True)["KQ3"]
        rows = list(ws.iter_rows(values_only=True))
        h = next(i for i, r in enumerate(rows[:20]) if "Mã quy tắc" in r)
        col = {v: i for i, v in enumerate(rows[h]) if v}
        out = {}
        for r in rows[h + 1:]:
            ma = r[col["Mã quy tắc"]]
            if ma:
                v = r[col["Số tiền liên quan (đồng)"]]
                out[ma] = dict(trang_thai=r[col["Trạng thái chạy"]], ket_qua=r[col["Kết quả"]],
                               so_tien=round(v) if isinstance(v, (int, float)) else None)
        return out

    def c10_quy_tac(self):
        kq3 = self.doc_kq3()
        if kq3 is None:
            self.ghi("C10", BO, "Không khai tệp KQ3")
            return
        bs = [m for m in kq3 if str(m).startswith("BS")]  # phát hiện bổ sung tô đỏ, ngoài bộ quy tắc
        kq3 = {m: v for m, v in kq3.items() if m not in bs}
        thieu = [m for m, v in kq3.items() if not v["trang_thai"]]
        n = int(self.cfg.get("so_quy_tac", 80))
        if bs:
            self.ghi("C10", DAT, f"KQ3: {len(bs)} dòng bổ sung ngoài bộ quy tắc", ", ".join(bs))
        self.ghi("C10", DAT if len(kq3) == n and not thieu else LOI, f"KQ3: {len(kq3)}/{n} quy tắc, {len(thieu)} chưa có trạng thái", ", ".join(thieu[:8]))

    def chuan_vang_path(self):
        return self.path.parent / self.cfg.get("chuan_vang", "chuan_vang.json")

    def c11_chuan_vang(self):
        p = self.chuan_vang_path()
        kq3 = self.doc_kq3()
        if kq3 is None or not p.is_file():
            self.ghi("C11", BO, "Chưa có chuẩn vàng (chạy --chot-chuan sau khi cán bộ chấp nhận kết quả)")
            return
        chuan = json.loads(p.read_text(encoding="utf-8"))["quy_tac"]
        khac = [f"{m}: {chuan.get(m)} -> {kq3.get(m)}" for m in sorted(set(chuan) | set(kq3)) if chuan.get(m) != kq3.get(m)]
        self.ghi("C11", LOI if khac else DAT, f"So chuẩn vàng: {len(khac)} quy tắc khác", " | ".join(khac[:10]))

    def chot(self):
        kq3 = self.doc_kq3()
        if kq3 is None:
            raise SystemExit("Không đọc được KQ3 để chốt chuẩn")
        p = self.chuan_vang_path()
        p.write_text(json.dumps(dict(chot_ngay=dt.date.today().isoformat(), tep=self.cfg["tep_ket_qua"]["kq3"], quy_tac=kq3),
                                ensure_ascii=False, indent=1), encoding="utf-8")
        print("Đã chốt chuẩn vàng:", p, len(kq3), "quy tắc")

    # ------------------------------------------------------------ chạy
    def chay(self):
        for ten in ("c01_hddt", "c03_to_khai", "c04_bang_ke", "c05_cong_no", "c07_kho", "c08_so_mua", "c09_ket_qua", "c10_quy_tac", "c11_chuan_vang"):
            try:
                getattr(self, ten)()
            except Exception as e:  # một cổng hỏng không được che các cổng còn lại, và phải tính là LỖI
                self.ghi(ten[:3].upper(), LOI, f"Cổng {ten} không chạy được", f"{type(e).__name__}: {e}")
        self.rows.sort(key=lambda r: r[0])
        return self.rows

    def xuat(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Cong_kiem"
        ws.append([f"CỔNG KIỂM HỒ SƠ - MST {self.cfg['mst']} - {dt.datetime.now():%d/%m/%Y %H:%M}"])
        ws["A1"].font = Font(name="Times New Roman", size=13, bold=True)
        ws.append(["Cổng", "Mức", "Nội dung", "Chi tiết"])
        for c in ws[2]:
            c.font = Font(name="Times New Roman", bold=True)
        mau = {LOI: "F4B6B6", CANH: "FFE699", DAT: "E2EFDA", BO: "D9D9D9"}
        for r in self.rows:
            ws.append(list(r))
            for c in ws[ws.max_row]:
                c.font = Font(name="Times New Roman", size=10)
                c.alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(ws.max_row, 2).fill = PatternFill("solid", fgColor=mau[r[1]])
        for col, w in zip("ABCD", (8, 12, 80, 110)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A3"
        out = self.kq / "_kiem"
        out.mkdir(exist_ok=True)
        p = out / f"Cong_kiem_{self.cfg['mst']}_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"
        wb.save(p)
        return p


def main(argv):
    if len(argv) < 2:
        raise SystemExit(__doc__)
    k = Kiem(argv[1])
    if "--chot-chuan" in argv:
        k.chot()
        return 0
    rows = k.chay()
    for cong, muc, nd, ct in rows:
        print(f"{cong} | {muc:9} | {nd}" + (f" | {ct[:200]}" if ct else ""))
    dem = defaultdict(int)
    for r in rows:
        dem[r[1]] += 1
    print("TỔNG:", dict(dem))
    print("Báo cáo:", k.xuat())
    return 1 if dem[LOI] else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv))
