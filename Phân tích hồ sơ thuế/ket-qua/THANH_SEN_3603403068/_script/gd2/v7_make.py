"""Vá bộ dựng sang v7 (TT05, TN17, KH02, GT07/08, phụ lục giải trình) và tạo các bước hậu kỳ."""
from pathlib import Path

D = Path(__file__).parent


def patch(name, pairs, backup=True):
    p = D / name
    s = p.read_text(encoding="utf-8")
    if backup:
        (D / (name + ".v6.bak")).write_text(s, encoding="utf-8")
    for old, new in pairs:
        assert old in s, (name, old[:80])
        s = s.replace(old, new)
    p.write_text(s, encoding="utf-8")


patch("kq3_data.py", [('    d["contracts"], d["dt511"], d["gv632"] = hd_match.build()\n', '''    d["contracts"], d["dt511"], d["gv632"] = hd_match.build()

    # công nợ: số dư gộp, tiền trả lại hai chiều
    d["refund_kh"] = [x for x in k.load(k.K12, "IN10_Chi_tien_mat") if str(x["TK_doi_ung"]).startswith("131")]
    d["refund_ncc"] = [t for y in YEARS for t in d["so_cai"][y]["331"]["txn"] if t["co"] and str(t["tkdu"]).startswith("11")]
    # nhập kho so sổ mua hàng và hóa đơn
    import contextlib, io, runpy
    with contextlib.redirect_stdout(io.StringIO()):
        nk = runpy.run_path(str(SCR / "nk.py"))
    d["nk"] = {n: nk[n] for n in ("pur", "direct", "invs", "items", "stock", "codes")}
''')])

patch("build_kq3.py", [
    ('SUF.replace("_v2.", "_v6.")', 'SUF.replace("_v2.", "_v7.")'), ("SUF.replace('_v2.', '_v5.')", "SUF.replace('_v2.', '_v6.')"),
    ("với bản v5", "với bản v6"), ('"Đổi so v5: "', '"Đổi so v6: "'), ('"Không đổi so v5"', '"Không đổi so v6"'), ('"A4": "v6"', '"A4": "v7"'),
    ('note=f"Ghép theo số HĐ và MST, sau đó theo ngày và số tiền ({d[\'fuzzy\']} dòng ghi khác số hoặc MST). Bảng kê thiếu ký hiệu HĐ",',
     'note=f"Ghép theo số HĐ và MST, sau đó theo ngày và số tiền, rồi theo MST, tiền, ngày lệch tối đa 5 ({d[\'fuzzy\']} dòng ghi khác số hoặc MST). Bảng kê thiếu ký hiệu HĐ"\n            + "".join(f". HĐ công ty ghi số {a[\'So_HD\']} thực tế là HĐĐT số {h[\'So_HD\']} ({vn(f(a[\'GT_chua_thue\']))}), không tính là thiếu" for a, h in d["renum"]),'),
    ('"KQ2.2 dùng số dư thuần TK 331 trên sổ nên không bật cờ; KQ3 dùng BCTC [311] là dư Có gộp"',
     '"KQ2.2 và KQ3 cùng dùng dư Có gộp TK 331 (khớp tổng hợp công nợ theo đối tượng)"'),
])

s = (D / "build_kq3.py").read_text(encoding="utf-8")
a = s.index('    d131 = {y: d["so_cai"][y]["131"]["ck"][1]')
z = s.index('    add("TT06"', a)
s = s[:a] + '''    kh = {y: sum(f(x["So_tien"]) for x in d["refund_kh"] if x["Ngay_CT"].year == y) for y in YEARS}
    ncc = {y: sum(t["co"] for t in d["refund_ncc"] if t["gs"].year == y) for y in YEARS}
    add("TT05", RUN, True, label="Sơ bộ", A="Người mua trả trước (dư Có gộp TK 131 cuối năm)", Av=f"2024: {vn(d['bs'][2024]['312'])}; 2025: {vn(d['bs'][2025]['312'])}",
        B="Tiền trả lại: cho khách bằng quỹ | người bán trả về", Bv=f"2024: {vn(kh[2024])} | {vn(ncc[2024])}; 2025: {vn(kh[2025])} | {vn(ncc[2025])}",
        tax="TNDN", V=d["bs"][2025]["312"], src=f"{K22}, sheet KQ2_CongNo_DoiTuong; BCTC [312]", docs="Hợp đồng, biên bản thanh lý, sao kê nhận và trả tiền, biên bản đối chiếu công nợ",
        note="Liên quan TN06. Việc ghép khoản trả lại với đối tượng dựa một phần vào số tiền; chưa đối chiếu sao kê",
        q="Giải trình số dư người mua trả trước, các khoản trả lại tiền ứng cho khách và các khoản người bán hoàn tiền (hợp đồng, chứng từ, đường đi của tiền).")
''' + s[z:]
a = s.index('    add("KH02", HOLD')
z = s.index('    add("KH03"', a)
s = s[:a] + '''    nk = d["nk"]
    direct = sum(x["gt"] for x in nk["direct"])
    early = [v for v in nk["invs"] if "trước ngày" in v[11] and v[7] >= 1e7]
    add("KH02", RUN, bool(direct or early), label="Sơ bộ", A="Mua mã vật tư ghi thẳng chi phí, giá vốn, XDCB (không qua kho)", Av=vn(direct),
        B="HĐ từ 10 triệu ghi nhập kho trước ngày hóa đơn", Bv=f"{len(early)} HĐ; {vn(sum(v[7] for v in early))}", tax="TNDN", V=direct,
        src=f"{K22}, sheet KQ2_NhapKho_HoaDon mục A, B, C", docs="Phiếu nhập, biên bản giao nhận, phiếu xuất, hồ sơ công trình sử dụng vật tư",
        note=f"Nhập kho theo XNT khớp sổ mua ghi TK 152 từng mã, hai năm. Phần không qua kho thuộc năm 2025. Chưa đối chiếu mặt hàng với HĐ gốc",
        q="Giải trình vật tư mua ghi thẳng chi phí, không nhập kho, và các hóa đơn lập sau ngày ghi nhập kho.")
''' + s[z:]

# phụ lục giải trình: công nợ và nhập kho
old = '    ws = S["9_TNCN_NLD"]\n'
assert old in s
s = s.replace(old, '''    nxt = ws.max_row + 2
    ws.cell(nxt, 1, "Chi tiền mặt trả lại cho khách hàng (đối ứng TK 131)").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Số phiếu", "Ngày", "TK đối ứng", "Số tiền", "Nội dung", "Đối tượng", "Giải trình của NNT"],
                [[x["So_phieu_chi"], x["Ngay_CT"], x["TK_doi_ung"], f(x["So_tien"]), x["Dien_giai"], x["Ten_doi_tuong"], None] for x in d["refund_kh"]], money=(4,))
    ws.cell(nxt + 1, 1, "Người bán hoàn tiền, từ 10 triệu (ghi Có TK 331, đối ứng tiền)").font = font(True, "1F4E78")
    table(ws, nxt + 2, ["Số chứng từ", "Ngày", "TK đối ứng", "Số tiền", "Nội dung", "", "Giải trình của NNT"],
          [[t["ct"], t["gs"], t["tkdu"], t["co"], t["dg"], None, None] for t in d["refund_ncc"] if t["co"] >= 1e7], money=(4,))

    ws = S["3_Ty_le_gia_von"]
    nxt = ws.max_row + 2
    ws.cell(nxt, 1, "Hóa đơn từ 10 triệu ghi nhập kho trước ngày hóa đơn").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Chứng từ", "Số HĐ", "Ngày ghi nhập", "Ngày hóa đơn", "Người bán", "Giá trị", "Giải trình của NNT"],
                [[v[6], v[1], v[3], v[2], v[5], v[7], None] for v in d["nk"]["invs"] if "trước ngày" in v[11] and v[7] >= 1e7], money=(6,))
    grp = defaultdict(float)
    for x in d["nk"]["direct"]:
        grp[(x["ct"], x["so"], x["ngay"], x["ten"], x["tk"])] += x["gt"]
    ws.cell(nxt + 1, 1, "Mua vật tư không qua kho, từ 10 triệu").font = font(True, "1F4E78")
    table(ws, nxt + 2, ["Chứng từ", "Số HĐ", "Ngày ghi", "TK ghi Nợ", "Người bán", "Giá trị", "Giải trình của NNT"],
          [[c, so, ng, tk, ten, v, None] for (c, so, ng, ten, tk), v in sorted(grp.items(), key=lambda kv: -kv[1]) if v >= 1e7], money=(6,))

''' + old, 1)
(D / "build_kq3.py").write_text(s, encoding="utf-8")

for src, dst, pairs in (
        ("add_status_v6.py", "add_status_v7.py", [("2024-2025_v6.xlsx", "2024-2025_v7.xlsx")]),
        ("post_gt_v6.py", "post_gt_v7.py", [("2024-2025_v6.xlsx", "2024-2025_v7.xlsx")]),
        ("fix_s7_v6.py", "fix_s7_v7.py", [("2024-2025_v6.xlsx", "2024-2025_v7.xlsx")])):
    t = (D / src).read_text(encoding="utf-8")
    for old_, new_ in pairs:
        assert old_ in t, (src, old_)
        t = t.replace(old_, new_)
    (D / dst).write_text(t, encoding="utf-8")
print("ok")
