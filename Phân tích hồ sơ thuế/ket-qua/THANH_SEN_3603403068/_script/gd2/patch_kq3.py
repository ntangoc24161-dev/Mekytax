"""Vá kq3_data.py và build_kq3.py cho bản KQ3 v3 (NCC theo nguyên tắc mới, TNCN có số liệu)."""
from pathlib import Path

D = Path(__file__).parent


def sub(text, old, new, count=1):
    assert text.count(old) >= 1, old[:70]
    return text.replace(old, new, count)


def cut(text, start, end, new):
    a, b = text.index(start), text.index(end)
    return text[:a] + new + text[b:]


# ---------- kq3_data ----------
p = D / "kq3_data.py"
(D / "kq3_data_v2.py.bak").write_text(p.read_text(encoding="utf-8"), encoding="utf-8")
s = p.read_text(encoding="utf-8")
s = sub(s, "import update_in07 as u7\n", "import redo_ncc as rn\nimport tncn_data\n")
s = cut(s, "    # NCC cảnh báo\n", "    # tiền mặt và cụm hóa đơn\n", '''    # NCC: so danh sách mua vào với F0 và danh sách công an (F1 chỉ tham khảo); so cả công ty đang xét
    sups = rn.suppliers()
    rec = rn.match(set(sups) | {NNT})
    flagged, f1 = [], []
    for mst, s in sups.items():
        lst = rec.get(mst, [])
        roles = {x["role"] for x in lst}
        group = "F0" if any(r.startswith("F0") for r in roles) else "Công an" if "Công an" in roles else None
        row = dict(mst=mst, ten=s["ten"], group=group, n=s["n"], gt={2024: s["y2024"], 2025: s["y2025"]}, total=s["total"], thue=s["thue"],
                   cv="; ".join(dict.fromkeys(x["cv"] for x in lst if x["cv"])) or "(sổ không ghi số)",
                   src="; ".join(dict.fromkeys(x["src"] for x in lst)), f1="F1 (bên mua)" in roles)
        if group:
            flagged.append(row)
        if row["f1"]:
            f1.append(row)
    d["sup"] = sorted(flagged, key=lambda s: -s["total"])
    d["f1"] = sorted(f1, key=lambda s: -s["total"])
    d["nnt_records"] = len(rec.get(NNT, []))
    d["risk_dates"] = json.loads((SCR / "risk.json").read_text(encoding="utf-8"))["modified"]
    d["mua_total"] = sum(f(x["GT_chua_thue"]) for x in inv["MUA"])
    d["ncc_total"] = sum(s["total"] for s in sups.values())
    top = sorted(sups.values(), key=lambda s: -s["total"])[:5]
    d["top5"] = [(s["mst"], s["ten"], s["total"]) for s in top]
    d["top5_ratio"] = sum(s["total"] for s in top) / d["ncc_total"]
    d["tncn"] = tncn_data.collect()

''')
s = s.replace('[("sup", [(s["mst"], s["group"]', '[("sup", [(s["mst"], s["group"]')
p.write_text(s, encoding="utf-8")

# ---------- build_kq3 ----------
p = D / "build_kq3.py"
(D / "build_kq3_v2.py.bak").write_text(p.read_text(encoding="utf-8"), encoding="utf-8")
s = p.read_text(encoding="utf-8")
s = sub(s, 'DST3 = OUT / f"KQ3_Ket_luan_danh_gia_{SUF}"\nDSTD = OUT / f"KQ3_Danh_gia_Dau_hieu_Bat_thuong_{SUF}"\nDSTG = OUT / f"KQ3_NNT_Giai_trinh_Chi_tiet_{SUF}"',
        'SUF3 = SUF.replace("_v2.", "_v3.")\nDST3 = OUT / f"KQ3_Ket_luan_danh_gia_{SUF3}"\nDSTD = OUT / f"KQ3_Danh_gia_Dau_hieu_Bat_thuong_{SUF3}"\nDSTG = OUT / f"KQ3_NNT_Giai_trinh_Chi_tiet_{SUF3}"\nOLD3 = OUT / f"KQ3_Ket_luan_danh_gia_{SUF}"')
s = sub(s, 'Av="IN05 (05-1/05-2), IN06, IN12, ĐKKD NCC, sao kê NH"', 'Av="IN06, IN12, ĐKKD NCC, sao kê NH, tờ khai TNCN quý, tra cứu thu nhập đa nguồn"')

# HD01, HD03
s = cut(s, "    # ---- hóa đơn, NCC\n", '    add("HD02", NODATA', '''    # ---- hóa đơn, NCC
    sup = d["sup"]
    risky = sum(s["total"] for s in sup)
    big = sup[0]
    nf0 = sum(s["group"] == "F0" for s in sup)
    add("HD01", RUN, bool(sup), label="Sơ bộ", obj=f"{len(sup)} NCC; lớn nhất {big['ten']} ({big['mst']})",
        A="NCC mua vào thuộc F0 hoặc danh sách công an", Av=f"{len(sup)} (F0: {nf0}; công an: {len(sup) - nf0})",
        B="Giá trị mua chưa thuế", Bv=risky, thr="Thuộc F0 hoặc danh sách công an", tax="GTGT", V=risky,
        src=f"{K21}, KQ2_NCC_mua_vao và IN07_NCC_CanhBao; sổ CVCBRR (sửa {d['risk_dates']['CVCBRR']}); sổ công an (sửa {d['risk_dates']['CA']})",
        ref="; ".join(f"{s['mst']} {s['group']} {s['cv'][:40]}" for s in sup),
        docs="Hợp đồng, đơn đặt hàng, phiếu nhập kho, biên bản giao nhận, UNC, phiếu chi, vận chuyển",
        note=f"Nguyên tắc cán bộ chốt: so công ty đang xét với F0, F1, công an ({d['nnt_records']} bản ghi) và so danh sách mua vào với F0, công an. "
             f"{len(d['f1'])} NCC là F1 chỉ để tham khảo, không tính. Dòng F0 duy nhất lấy từ cột bên bán sheet F1, cần kiểm lại sổ",
        q=f"Chứng minh giao dịch mua hàng với {big['ten']} (MST {big['mst']}) và các NCC thuộc F0 hoặc danh sách công an là có thật.")
''')
s = sub(s, 'A="Mua từ NCC F0/F1 / tổng mua"', 'A="Mua từ NCC F0 hoặc công an / tổng mua"')
s = sub(s, 'src=f"{K21}, KQ2_NCC_mua_vao ô E5", docs="Như HD01")', 'src=f"{K21}, KQ2_NCC_mua_vao ô E17", docs="Như HD01", note="Bản v2 tính cả F1 (5,72%); v3 chỉ tính F0 và công an")')
s = sub(s, 'src=f"{K21}, KQ2_NCC_mua_vao ô H5, I5"', 'src=f"{K21}, KQ2_NCC_mua_vao ô E18, F18"')
s = sub(s, 'A="Người mua có trong F0/F1/công an"', 'A="Người mua có trong F0/F1/công an (và bản thân NNT)"')

# LD
s = cut(s, '    for code in ("LD01", "LD02", "LD03", "LD04", "LD05"):\n', '    for code in ("LK01", "LK02"):\n', '''    tn = d["tncn"]
    tnct = {y: sum(x["tnct"] for x in tn[y]["a"] + tn[y]["c"]) for y in YEARS}
    s334 = {y: d["so_cai"][y]["334"]["cs"][1] for y in YEARS}
    add("LD01", NODATA, tax="TNCN", missing="Tờ khai TNCN quý 05/KK-TNCN 2024-2025",
        note=f"Đã có quyết toán: thu nhập chịu thuế 2024 {vn(tnct[2024])}; 2025 {vn(tnct[2025])}")
    add("LD02", NODATA, tax="TNCN", missing="Chi phí lương trên BCTC (BCTC không tách chỉ tiêu này)",
        note=f"Tham khảo sổ cái: phát sinh Có TK 334 2024 {vn(s334[2024])} so TNCT {vn(tnct[2024])}; 2025 {vn(s334[2025])} so {vn(tnct[2025])}. "
             f"Cần bảng lương để kết luận")
    nw = {y: [x for x in tn[y]["c"] if not x["thue"]] for y in YEARS}
    add("LD03", RUN, any(nw.values()), label="Sơ bộ", period="2024", A="Người trên phụ lục 05-2 không bị khấu trừ 10%",
        Av=f"2024: {len(nw[2024])}; 2025: {len(nw[2025])}", B="Thu nhập chịu thuế của nhóm này", Bv=sum(x["tnct"] for y in YEARS for x in nw[y]),
        thr="P19 = 10% (khi không có cam kết 02/CK-TNCN)", tax="TNCN", V=sum(x["tnct"] for y in YEARS for x in nw[y]),
        src=f"{K21}, KQ2_TNCN_LD2; phụ lục 05-2/BK-QTT-TNCN", docs="Cam kết 02/CK-TNCN, hợp đồng, chứng từ chi trả, chấm công",
        note="Chưa biết có cam kết hay không; số tiền là thu nhập chịu thuế, không phải số thuế truy thu",
        q="Cung cấp cam kết 02/CK-TNCN và hồ sơ của 21 người trên phụ lục 05-2 năm 2024 không bị khấu trừ thuế.")
    dup = 0
    for y in YEARS:
        ids = [x["cccd"] for x in tn[y]["a"] + tn[y]["c"] if x["cccd"]]
        dup += len(ids) - len(set(ids))
    add("LD04", RUN, dup > 0, A="Trùng CCCD trong cùng năm quyết toán", Av=dup, tax="TNCN", src="Phụ lục 05-1, 05-2",
        note="Chỉ xét trùng CCCD; chưa xét thu nhập nhiều nguồn vì không có tệp tra cứu đa nguồn")
    add("LD05", NODATA, tax="TNCN", missing="Sản lượng, chấm công, danh sách BHXH")
''')

# header, AE
s = sub(s, '"A4": "v2", "F4": "1.4"', '"A4": "v3", "F4": "1.4"')
s = sub(s, '"F5": "KQ1.3 v2, KQ2.1 v2, KQ2.2 v2.', '"F5": "KQ1.3 v2, KQ2.1 v2 (đã sửa NCC, TNCN), KQ2.2 v2.')
s = sub(s, '"AE": "Bản KQ3 đầu tiên của bộ v2",', '"AE": changed(code, r, level),')
s = sub(s, "def fill_kq3(d, R, rules, tcs, files, order):\n", '''def changed(code, r, level):
    """So trạng thái, kết quả, mức, số tiền với bản v2."""
    if not hasattr(changed, "old"):
        ws = openpyxl.load_workbook(OLD3, read_only=True, data_only=True)["KQ3"]
        changed.old = {row[3]: (row[14], row[15], row[17], row[21]) for row in ws.iter_rows(min_row=10, values_only=True) if row[3]}
    o = changed.old[code]
    n = (r["status"], r["result"], level, r.get("V") if r["result"] == "Có phát hiện" else None)
    parts = []
    for name, a, b in zip(("trạng thái", "kết quả", "mức", "số tiền"), o, n):
        same = abs(float(a) - float(b)) < 1 if isinstance(a, (int, float)) and isinstance(b, (int, float)) else (a or None) == (b or None)
        if not same:
            sa = vn(a) if isinstance(a, (int, float)) else a or "trống"
            sb = vn(b) if isinstance(b, (int, float)) else b or "trống"
            parts.append(f"{name}: {sa} → {sb}")
    return "Đổi so v2: " + "; ".join(parts) if parts else "Không đổi so v2"


def fill_kq3(d, R, rules, tcs, files, order):
''')

# file giải trình: NCC và TNCN
s = sub(s, 'title(ws, f"NHÀ CUNG CẤP CÓ TRONG SỔ CẢNH BÁO RỦI RO / SỔ CÔNG AN - {head}", "Giá trị lấy từ HĐĐT mua vào 2024-2025.")',
        'title(ws, f"NHÀ CUNG CẤP THUỘC F0 HOẶC DANH SÁCH CÔNG AN - {head}", "Cơ sở: HĐĐT hợp bảng kê mua vào 2024-2025. F1 liệt kê riêng ở cuối để tham khảo.")')
s = sub(s, '    ws = S["2_NCC_DKKD_bat_thuong"]', '''    end = ws.max_row + 2
    ws.cell(end, 1, "Tham khảo: nhà cung cấp có tên ở cột bên mua của sheet F1 (không tính vào HD01, HD03)").font = font(True, "1F4E78")
    table(ws, end + 1, ["MST", "Tên nhà cung cấp", "Nhóm", "Nguồn", "Số công văn", "Số HĐ", "Mua 2024", "Mua 2025", "Tổng chưa thuế", "Thuế GTGT"],
          [[s["mst"], s["ten"], "F1", s["src"], s["cv"], s["n"], s["gt"][2024], s["gt"][2025], s["total"], s["thue"]] for s in d["f1"]], money=(7, 8, 9, 10))

    ws = S["2_NCC_DKKD_bat_thuong"]''')
s = cut(s, '    ws = S["9_TNCN_NLD"]\n', "    for ws_ in g.worksheets:\n", '''    ws = S["9_TNCN_NLD"]
    title(ws, f"THUẾ TNCN - NGƯỜI LAO ĐỘNG - {head}", "Nguồn: quyết toán 05/QTT-TNCN và phụ lục 05-1, 05-2 bản nộp sau cùng.")
    tn = d["tncn"]
    nxt = table(ws, 4, ["Năm", "Người trên 05-1", "Người trên 05-2", "Tổng thu nhập chịu thuế", "Thuế đã khấu trừ", "Phát sinh Có TK 334 (sổ)"],
                [[str(y), len(tn[y]["a"]), len(tn[y]["c"]), sum(x["tnct"] for x in tn[y]["a"] + tn[y]["c"]),
                  sum(x["thue"] for x in tn[y]["a"] + tn[y]["c"]), d["so_cai"][y]["334"]["cs"][1]] for y in YEARS], money=(4, 5, 6))
    ws.cell(nxt, 1, "Người trên phụ lục 05-2 không bị khấu trừ 10%").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Năm", "Họ và tên", "MST cá nhân", "Số CCCD", "Thu nhập chịu thuế", "Có cam kết 02/CK-TNCN? (NNT trả lời)"],
                [[str(y), x["ten"], x["mst"], x["cccd"], x["tnct"], None] for y in YEARS for x in tn[y]["c"] if not x["thue"]], money=(5,))
    ws.cell(nxt, 1, "Tài liệu đề nghị cung cấp").font = font(True, "1F4E78")
    table(ws, nxt + 1, ["Tài liệu", "Tình trạng"], [["Cam kết 02/CK-TNCN", "Chưa nhận"], ["Tờ khai 05/KK-TNCN các quý 2024, 2025", "Chưa có"],
                                                    ["Bảng lương, hợp đồng lao động, chấm công, danh sách BHXH", "Chưa nhận"]])
    for col, w in zip("ABCDEF", (44, 30, 18, 20, 22, 36)):
        ws.column_dimensions[col].width = w
''')
p.write_text(s, encoding="utf-8")
print("da va xong")
