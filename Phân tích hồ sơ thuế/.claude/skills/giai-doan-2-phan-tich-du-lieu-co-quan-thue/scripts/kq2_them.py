"""Phần thêm của KQ2: xét lương chủ DNTN, chủ TNHH MTV; doanh thu - giá vốn theo mặt hàng; chứng từ lệch ngày với hóa đơn."""
import collections
import itertools

from openpyxl.styles import Font

from kq2_chung import MONEY, ghi_chu, hang, put, tieu_de, tv


def loai_luong_chu(ws, d, tncn):
    """Chỉ chạy khi cấu hình khai `loai_hinh` (DNTN hoặc TNHH MTV cá nhân) và `chu_so_huu`. Thiếu thì bỏ qua và ghi chú."""
    loai, chu = d.h.cfg.get("loai_hinh", ""), d.h.cfg.get("chu_so_huu", "")
    if not (loai.upper().startswith(("DNTN", "TNHH MTV")) and chu):
        d.ghi_chu.append("Chưa khai loai_hinh, chu_so_huu: không xét loại lương chủ doanh nghiệp")
        return None
    r = 160
    tieu_de(ws, r, f"PHẦN VIII. XÉT LƯƠNG CỦA CHỦ DOANH NGHIỆP ({loai}; chủ: {chu})",
            ["Năm", "Lao động trên QTT", "TNCT của chủ trên 05-1", "PS Có TK 334", "Chi tiền ghi nội dung lương", "Số loại chi phí lương chủ", "Nhận định"])
    kq = {}
    for i, y in enumerate(d.ky):
        v = tncn.get(y)
        cua_chu = sum(x["tnct"] for x in v["a"] if tv.ten_chuan(x["ten"]) == tv.ten_chuan(chu)) if v else None
        tk334 = round(sum(l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith("334")))
        chi = round(sum(l["co"] for l in d.nkc if l["y"] == y and l["tk"].startswith(("111", "112")) and "lương" in (l["dg"] or "").lower()))
        loai_so = max(cua_chu or 0, 0)
        nhan = ("Không thấy lương hạch toán, kê khai: chưa có số để loại" if not (tk334 or chi or loai_so)
                else "Có số lương: đối chiếu bảng lương, xác định phần của chủ")
        kq[y] = dict(lao_dong=v and v["ct16"], tnct_chu=cua_chu, tk334=tk334, chi=chi, loai=loai_so, nhan=nhan)
        hang(ws, r + 2 + i, [y, v["ct16"] if v else "Chưa đủ nguồn", cua_chu if cua_chu is not None else "Chưa đủ nguồn", tk334, chi, loai_so, nhan],
             dang={"A": "0", "B": "0"})
    ghi_chu(ws, f"A{r + 2 + len(d.ky)}", "Số người theo tờ khai quyết toán TNCN, chưa phải số lao động thực tế. Chưa có bảng lương, hợp đồng lao động, danh sách BHXH.")
    return kq


def mat_hang_va_ngay(wb, d, theo_hd=False, kq22_khoa=None):
    ws = wb.create_sheet("KQ2_511_632_MatHang", wb.sheetnames.index("KQ2_511_632") + 1)
    ws["A1"].value = "DOANH THU - GIÁ VỐN THEO MẶT HÀNG VÀ CHỨNG TỪ LỆCH NGÀY VỚI HÓA ĐƠN"
    ws["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ghi_chu(ws, "A2", f"MST: {d.h.mst} | Tên mặt hàng lấy từ diễn giải nhật ký chung (phần sau dấu ' - '). Hóa đơn điện tử không có mặt hàng, số lượng nên chưa so được đơn giá.")
    tieu_de(ws, 3, "A. Theo mặt hàng", ["Năm", "Mặt hàng", "Doanh thu TK 511", "Giá vốn TK 632", "Lãi gộp", "Giá vốn / Doanh thu"])
    r, lo = 5, {}
    if theo_hd:
        put(ws, "A5", "Chưa đủ nguồn: diễn giải nhật ký chung ghi tên khách hàng, không ghi tên hàng. Cần sổ chi tiết bán hàng theo mặt hàng.")
        r = 6
    for y in [] if theo_hd else d.ky:
        g = collections.OrderedDict()
        for l in d.nkc:
            if l["y"] != y or l["du"].startswith("911") or not l["tk"].startswith(("511", "632")):
                continue
            ten = " ".join((l["dg"] or "").split(" - ", 1)[-1].split())
            s = g.setdefault(ten.lower(), [ten, 0.0, 0.0])
            if l["tk"].startswith("511"):
                s[1] += l["co"] - l["no"]
            else:
                s[2] += l["no"] - l["co"]
        ds = sorted(g.values(), key=lambda s: s[1] - s[2])
        am = [s for s in ds if s[1] - s[2] < 0]
        lo[y] = (len(am), len(ds), round(sum(s[2] - s[1] for s in am)), [(s[0], s[2] / s[1]) for s in am if s[1]])
        for ten, dt_, gv in ds:
            hang(ws, r, [y, ten, round(dt_), round(gv)], dang={"A": "0"})
            put(ws, f"E{r}", f"=C{r}-D{r}", MONEY)
            put(ws, f"F{r}", f'=IF(C{r}=0,"",D{r}/C{r})', "0.00")
            r += 1

    r += 1
    tieu_de(ws, r, "B. Chứng từ doanh thu không cùng ngày với hóa đơn bán cùng số",
            ["Năm", "Số", "Ngày ghi sổ", "Ngày hóa đơn", "Số ngày hóa đơn sau sổ", "Doanh thu trên sổ", "Tiền trên hóa đơn"])
    r += 2
    lech, tong_khop, hd_thua = [], 0, []
    co_hd = {x["nam"] for x in d.hddt if x["chieu"] == "BAN"}
    for y in [y for y in d.ky if y in co_hd]:
        # Sổ 511 ghi số chứng từ (TH-01-2023-007), không phải số hóa đơn, nên khớp theo NGÀY và TIỀN, mỗi HĐ dùng một lần.
        # so: số HĐ ghi trong diễn giải (chỉ khi có); không ghi thì khóa "#số chứng từ" và chỉ khớp theo ngày và tiền
        g = collections.defaultdict(float)
        for l in d.nkc:
            if l["y"] == y and l["tk"].startswith("511") and not l["du"].startswith("911"):
                k = kq22_khoa(l) if theo_hd else l["ct"]
                so = tv.so_hd(k) if theo_hd and k != l["ct"] else "#" + l["ct"]
                g[(l["gs"], so)] += l["co"] - l["no"]
        ban = [x for x in d.hddt if x["chieu"] == "BAN" and x["nam"] == y]
        dau_hd = min(x["ngay"] for x in ban)  # trước ngày này chưa dùng HĐĐT
        da_dung = set()

        def ung_vien(ngay, so):
            return [i for i, x in enumerate(ban) if i not in da_dung and x["ngay"] == ngay
                    and (so.startswith("#") or tv.so_hd(x["so"]) == so)]

        for (ngay, so), v in sorted(g.items()):
            if ngay < dau_hd and theo_hd:
                continue
            pool = ung_vien(ngay, so)
            chon = next((i for i in pool if abs(ban[i]["gt"] - v) <= 1000), None)
            if chon is not None:
                da_dung.add(chon)
                tong_khop += 1
                continue
            cap = next(((a, b) for a, b in itertools.combinations(pool, 2)
                        if abs(ban[a]["gt"] + ban[b]["gt"] - v) <= 1000), None)
            if cap is not None:
                da_dung.update(cap)
                tong_khop += 1
                continue
            khac = [x for i, x in enumerate(ban) if i not in da_dung and x["ngay"] != ngay and abs(x["gt"] - v) <= 1000]
            x = khac[0] if khac else None
            lech.append((y, so, ngay, x and x["ngay"], v))
            hang(ws, r, [y, so.lstrip("#"), ngay, x["ngay"] if x else "Không thấy", (x["ngay"] - ngay).days if x else None, round(v), round(x["gt"]) if x else None],
                 dang={"A": "0", "B": "@", "E": "0"})
            r += 1
        hd_thua += [x for i, x in enumerate(ban) if i not in da_dung]  # kiểm ngược: HĐ bán không có chứng từ 511 cùng ngày và tiền
    ghi_chu(ws, f"A{r}", f"{tong_khop} chứng từ 511 khớp ngày và tiền với hóa đơn (mỗi hóa đơn dùng một lần); {len(lech)} chứng từ 511 liệt kê ở trên.")
    ghi_chu(ws, f"A{r + 1}", f"{len(hd_thua)} hóa đơn bán không có chứng từ 511 cùng ngày và tiền, tổng {round(sum(x['gt'] for x in hd_thua)):,} đồng.")
    for col, w in zip("ABCDEFG", (10, 34, 18, 18, 18, 18, 18)):
        ws.column_dimensions[col].width = w
    return dict(lo=lo, lech=lech, khop=tong_khop, hd_thua=len(hd_thua), hd_thua_tien=round(sum(x["gt"] for x in hd_thua)))
