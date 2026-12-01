"""Vá kq3_data.py và build_kq3.py cho KQ3 v4."""
from pathlib import Path

D = Path(__file__).parent


def sub(text, old, new, count=1):
    assert old in text, "khong thay: " + old[:80]
    return text.replace(old, new, count)


def cut(text, start, end, new):
    a, b = text.index(start), text.index(end)
    assert a < b
    return text[:a] + new + text[b:]


# ===== kq3_data =====
p = D / "kq3_data.py"
s = p.read_text(encoding="utf-8")
(D / "kq3_data_v3.py.bak").write_text(s, encoding="utf-8")
s = sub(s, "import tncn_data\n", "import tncn_data\nimport tncn_multi\nimport tncn_parts\n")
# ghép thêm theo ngày + tiền (bảng kê ghi khác số HĐ hoặc MST)
s = sub(s, '''    d["only_bk"] = [x for kk, v in b.items() if kk not in a for x in v]
    d["only_hd"] = [x for kk, v in a.items() if kk not in b for x in v]
''', '''    rest_bk = [x for kk, v in b.items() if kk not in a for x in v]
    rest_hd = [x for kk, v in a.items() if kk not in b for x in v]
    used = set()
    d["only_bk"] = []
    for x in rest_bk:
        hit = None
        for i, h in enumerate(rest_hd):
            if i not in used and str(h["Ngay_HD"])[:10] == str(x["Ngay_HD"])[:10] and abs(f(h["GT_chua_thue"]) - f(x["GT_chua_thue"])) < 2:
                ka, kb = key(h, "So_HD", "MST_DoiTac_chuan"), key(x, "So_HD", "MST_chuan")
                if ka[0] == kb[0] or ka[1] == kb[1]:
                    hit = i
                    break
        if hit is None:
            d["only_bk"].append(x)
        else:
            used.add(hit)
    d["only_hd"] = [h for i, h in enumerate(rest_hd) if i not in used]
    d["fuzzy"] = len(used)
''')
# NCC: chỉ sheet F0
s = cut(s, "    # NCC: so danh sách mua vào với F0 và danh sách công an", "    d[\"tncn\"] = tncn_data.collect()", '''    # NCC: danh sách mua vào CHỈ so sheet F0 (cán bộ chốt); công ty đang xét so F0, F1, công an
    by_sup, names = defaultdict(float), {}
    for x in inv["MUA"]:
        m_ = (rn.mr.msts(x["MST_DoiTac_chuan"]) or [str(x["MST_DoiTac_chuan"])])[0]
        by_sup[m_] += f(x["GT_chua_thue"])
        names[m_] = x["Ten_NB"]
    for x in d["only_bk"]:
        m_ = (rn.mr.msts(x["MST_chuan"]) or [str(x["MST_chuan"])])[0]
        by_sup[m_] += f(x["GT_chua_thue"])
        names.setdefault(m_, x["Ten_DoiTac"])
    rec = rn.match(set(by_sup) | {NNT})
    d["sup"] = sorted((dict(mst=m_, ten=names[m_], group="F0", total=v, cv="; ".join(x["cv"] for x in rec[m_] if x["role"] == "F0"))
                       for m_, v in by_sup.items() if any(x["role"] == "F0" for x in rec.get(m_, []))), key=lambda r: -r["total"])
    d["n_sup"] = len(by_sup)
    d["nnt_records"] = len(rec.get(NNT, []))
    d["risk_dates"] = json.loads((SCR / "risk.json").read_text(encoding="utf-8"))["modified"]
    d["mua_total"] = sum(f(x["GT_chua_thue"]) for x in inv["MUA"])
    d["ncc_total"] = sum(by_sup.values())
    top = sorted(by_sup.items(), key=lambda kv: -kv[1])[:5]
    d["top5"] = [(m_, names[m_], v) for m_, v in top]
    d["top5_ratio"] = sum(v for _, v in top) / d["ncc_total"]
    d["multi"] = tncn_multi.collect()
    d["id_issues"], _ = tncn_multi.identity_check(d["multi"])
    d["parts"] = tncn_parts.compute()
''')
s = s.replace('''    print("sup", [(s["mst"], s["group"], vn(s["total"]), s["n"]) for s in d["sup"]])\n''', '''    print("sup F0", [(s["mst"], vn(s["total"])) for s in d["sup"]])\n''')
p.write_text(s, encoding="utf-8")

# ===== build_kq3 =====
p = D / "build_kq3.py"
s = p.read_text(encoding="utf-8")
(D / "build_kq3_v3.py.bak").write_text(s, encoding="utf-8")
s = sub(s, 'SUF3 = SUF.replace("_v2.", "_v3.")', 'SUF3 = SUF.replace("_v2.", "_v4.")')
s = sub(s, 'OLD3 = OUT / f"KQ3_Ket_luan_danh_gia_{SUF}"', 'OLD3 = OUT / f"KQ3_Ket_luan_danh_gia_{SUF.replace(\'_v2.\', \'_v3.\')}"')
s = s.replace('"""So trạng thái, kết quả, mức, số tiền với bản v2."""', '"""So trạng thái, kết quả, mức, số tiền với bản v3."""')
s = sub(s, 'return "Đổi so v2: " + "; ".join(parts) if parts else "Không đổi so v2"', 'return "Đổi so v3: " + "; ".join(parts) if parts else "Không đổi so v3"')
s = sub(s, '"A4": "v3"', '"A4": "v4"')
s = sub(s, '"F5": "KQ1.3 v2, KQ2.1 v2 (đã sửa NCC, TNCN), KQ2.2 v2.', '"F5": "KQ1.3 v2, KQ2.1 và KQ2.2 v2 (đã sửa). HĐ chỉ loại mã 4, 6; NCC mua vào chỉ so sheet F0.')

# GT01, TN02, DQ07: bỏ tham chiếu cũ
s = sub(s, '''        V=sum(abs(v) for *_, v in g1), src=f"{K21}, KQ2_Doi_chieu_GTGT, Phần II dòng 156-165",
        ref="Q2/2025 chênh đúng bằng HĐ số 12 và 13 (trạng thái 2): 23.402.000 + 64.337.000",
        docs="HĐ số 12, 13/2025, HĐ thay thế, tờ khai Q2/2025", q="Giải trình HĐ số 12, 13 năm 2025 đã được thay thế bằng hóa đơn nào, kê khai ở kỳ nào.")''',
        '''        V=sum(abs(v) for *_, v in g1), src=f"{K21}, KQ2_Doi_chieu_GTGT, Phần II", docs="Tờ khai, HĐ bán ra theo quý",
        note="Bản v3 báo chênh 87.739.000 do loại nhầm hóa đơn thay thế", q="Giải trình chênh doanh thu HĐĐT so tờ khai.")''')
s = sub(s, 'add("GT01", RUN, bool(g1), label="Sơ bộ", period="Q2/2025",', 'add("GT01", RUN, bool(g1), label="Sơ bộ",')
s = sub(s, 'add("TN02", RUN, any(abs(v) > 1000 for v in tn2.values()), label="Sơ bộ", period="2025",', 'add("TN02", RUN, any(abs(v) > 1000 for v in tn2.values()), label="Sơ bộ",')
s = sub(s, '''        ref="Cùng nguyên nhân với GT01 (HĐ số 12, 13/2025)", docs="HĐ thay thế", q="Giải trình chênh doanh thu TNDN 2025 so với HĐĐT.")''',
        '''        docs="Tờ khai TNDN, HĐ bán ra", q="Giải trình chênh doanh thu TNDN so với HĐĐT.")''')
s = sub(s, '''        ref="Ví dụ: HĐ bán số 12, 13 năm 2025 (trạng thái 2) tổng 87.739.000; HĐ mua 1241 là 437.395.000",
        q="Đề nghị giải trình các hóa đơn đã bị thay thế, điều chỉnh hoặc hủy nhưng vẫn nằm trên bảng kê.")''',
        '''        note="Chỉ xét HĐ đã bị thay thế (mã 4) hoặc đã hủy (mã 6)",
        q="Giải trình hóa đơn đã hủy hoặc đã bị thay thế nhưng vẫn nằm trên bảng kê.")''')
s = sub(s, 'q=f"Giải trình chênh lệch giữa HĐĐT mua vào và chỉ tiêu {tname} các quý, nhất là Q4/2024 và Q4/2025.")',
        'q=f"Giải trình chênh lệch giữa HĐĐT mua vào và chỉ tiêu {tname} các quý, nhất là Q4/2025.")')
s = sub(s, 'note="Ghép theo số hóa đơn và MST (bảng kê thiếu ký hiệu)",',
        'note=f"Ghép theo số HĐ và MST, sau đó theo ngày và số tiền ({d[\'fuzzy\']} dòng ghi khác số hoặc MST). Bảng kê thiếu ký hiệu HĐ",')

# HD01, HD03
s = cut(s, "    # ---- hóa đơn, NCC\n", '    add("HD02", NODATA', '''    # ---- hóa đơn, NCC
    sup = d["sup"]
    risky = sum(s["total"] for s in sup)
    add("HD01", RUN, bool(sup), label="Sơ bộ", A="NCC mua vào thuộc sheet F0", Av=f"{len(sup)} / {d['n_sup']}", B="Giá trị mua", Bv=risky,
        thr="Thuộc sheet F0 của sổ cảnh báo", tax="GTGT", V=risky,
        src=f"{K21}, KQ2_NCC_mua_vao, IN07; sổ CVCBRR (sửa {d['risk_dates']['CVCBRR']})",
        note=f"Cán bộ chốt: danh sách mua vào chỉ so sheet F0; không tính danh sách công an và F1 (khác quyết định K2). "
             f"Công ty đang xét so F0, F1, công an: {d['nnt_records']} bản ghi. Một số NCC (gồm TM Grow) có trong danh sách công an, theo dõi riêng")
''')
s = sub(s, 'A="Mua từ NCC F0 hoặc công an / tổng mua"', 'A="Mua từ NCC thuộc sheet F0 / tổng mua"')
s = sub(s, 'docs="Như HD01", note="Bản v2 tính cả F1 (5,72%); v3 chỉ tính F0 và công an")', 'docs="Như HD01")')
s = sub(s, 'src=f"{K21}, KQ2_NCC_mua_vao ô E17"', 'src=f"{K21}, KQ2_NCC_mua_vao ô E14"')
s = sub(s, 'src=f"{K21}, KQ2_NCC_mua_vao ô E18, F18"', 'src=f"{K21}, KQ2_NCC_mua_vao ô E15, F15"')

# DT02: tách cặp mã gần giống
s = cut(s, '    udt = sum(f(r[3]) for r in un)\n', '    d3 = {y:', '''    udt = sum(f(r[3]) for r in un)
    ugv = sum(f(r[4]) for r in un)
    far = [r for r in un if "gần giống" not in str(r[8] or "") and r[1] != "Giá vốn ghi thẳng TK 632"]
    fdt = sum(f(r[3]) for r in far)
    add("DT02", RUN, bool(un), label="Sơ bộ", A="Doanh thu không ghép được giá vốn, không có mã gần giống", Av=fdt,
        B="Trước khi tách các cặp mã gần giống", Bv=f"doanh thu {vn(udt)}; giá vốn {vn(ugv)}", M=f"{len(un)} dòng chưa ghép", tax="TNDN", V=fdt,
        src=f"{K22}, KQ2_511_632 cột G, I", docs="Danh mục hợp đồng, phụ lục, nghiệm thu, bảng tập hợp chi phí",
        note="Các cặp mã gần giống (HD12 và 12/HĐKT; 04/2025 HĐKT và KĐKT; 24/2024; 704) CHỜ cán bộ xác nhận, chưa gộp. Nếu HD12 là một thì hợp đồng lỗ 31,3 triệu",
        q="Lập bảng đối chiếu mã hợp đồng giữa sổ doanh thu 511 và bảng tập hợp chi phí.")
''')
s = sub(s, 'note="Là danh sách phải xuất trình chứng từ chuyển khoản, chưa phải vi phạm", ',
        'note="Danh sách phải xuất trình chứng từ chuyển khoản, chưa phải vi phạm. Chỉ 8 cụm (198.350.838) mà từng hóa đơn đều dưới ngưỡng (nghi chia nhỏ)", ')

# TNCN
s = sub(s, '''        note="Chưa biết có cam kết hay không; số tiền là thu nhập chịu thuế, không phải số thuế truy thu",''',
        '''        note=f"Chưa biết có cam kết hay không; {sum(1 for x in d['parts']['risk'] if x['bk'] == '05-2' and x['other'])} người trong nhóm có thu nhập nơi khác cùng năm. "
             f"Số tiền là thu nhập chịu thuế, không phải số thuế truy thu. 05-1 năm 2025 có {sum(1 for x in d['parts']['risk'] if x['bk'] == '05-1' and x['nam'] == 2025)} người không có bảo hiểm được trừ",''')
s = cut(s, '    dup = 0\n    for y in YEARS:\n', '    add("LD05", NODATA', '''    iss = d["id_issues"]
    other = sum(1 for p_ in d["multi"] if p_["noi_khac"] > 0)
    mst_diff = sum(1 for w in d["parts"]["wrong"] if any("MST trên quyết toán khác" in e for e in w["errs"]))
    add("LD04", RUN, bool(iss) or other > 0, label="Sơ bộ", A="CCCD đứng tên người khác giữa quyết toán và tra cứu", Av=len(iss),
        B="Dòng người-năm có thu nhập nơi khác", Bv=other, M=f"{mst_diff} người MST trên quyết toán khác MST tra cứu", tax="TNCN",
        V=sum(i["tnct"] for i in iss), obj="; ".join(f"{i['ten']} (CCCD {i['cccd']})" for i in iss),
        src=f"{K21}, KQ2_TNCN_LD2 Phần II, V, VI; tra cứu đa nguồn thư mục 3.3",
        docs="CCCD gốc, hợp đồng, chứng từ chi trả, chấm công, xác nhận của người lao động",
        note="2024: quyết toán ghi Nguyễn Bá Phong và Dương Tấn Phát, tra cứu ghi hai CCCD này là Nguyễn Công Cảnh và Nguyễn Trọng Ánh. Chưa đủ kết luận khai khống",
        q="Giải trình danh tính người nhận thu nhập: Nguyễn Bá Phong (CCCD 034092020241), Dương Tấn Phát (CCCD 001096008167) và các trường hợp MST không thống nhất.")
''')
s = sub(s, 'Av="IN06, IN12, ĐKKD NCC, sao kê NH, tờ khai TNCN quý, tra cứu thu nhập đa nguồn"', 'Av="IN06, IN12, ĐKKD NCC, sao kê NH, tờ khai TNCN quý"')

# chuỗi bằng chứng: chỉ khi có NCC F0
s = cut(s, "    # chuỗi bằng chứng cho NCC lớn nhất thuộc danh sách cảnh báo\n", "    head = {\n", "")

# file giải trình: NCC
s = cut(s, '    ws = S["1_NCC_F0_CanhBao"]\n', '    ws = S["2_NCC_DKKD_bat_thuong"]', '''    ws = S["1_NCC_F0_CanhBao"]
    title(ws, f"NHÀ CUNG CẤP MUA VÀO THUỘC SHEET F0 - {head}", "Danh sách mua vào chỉ so sheet F0 của sổ cảnh báo (cán bộ chốt).")
    flagged = {s["mst"] for s in d["sup"]}
    table(ws, 4, ["MST", "Tên nhà cung cấp", "Số công văn", "Giá trị mua", "Giải trình của NNT"],
          [[s["mst"], s["ten"], s["cv"], s["total"], None] for s in d["sup"]] or
          [["-", f"Không nhà cung cấp nào trong {d['n_sup']} nhà cung cấp trùng sheet F0", None, None, None]], (16, 80, 30, 20, 34), money=(4,))

''')
s = sub(s, '''          [[s["mst"], s["ten"], "Chưa tra", None, "NCC thuộc danh sách cảnh báo, ưu tiên tra"] for s in d["sup"]], (16, 52, 18, 16, 44))''',
        '''          [[mst, n_, "Chưa tra", None, "Một trong 5 NCC lớn nhất, ưu tiên tra"] for mst, n_, _ in d["top5"]], (16, 52, 18, 16, 44))''')
s = sub(s, '"Tỷ trọng", "Có trong sổ cảnh báo"]', '"Tỷ trọng", "Có trong sheet F0"]')
s = sub(s, '''    ws.cell(nxt, 1, "Tài liệu đề nghị cung cấp").font = font(True, "1F4E78")
    table(ws, nxt + 1, ["Tài liệu", "Tình trạng"], [["Cam kết 02/CK-TNCN", "Chưa nhận"],''', '''    ws.cell(nxt, 1, "Thông tin định danh không thống nhất").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Năm", "Họ và tên (quyết toán)", "MST", "CCCD", "Thu nhập chịu thuế", "Nội dung / Giải trình của NNT"],
                [[str(w["nam"]), w["ten"], w["mst"], w["cccd"], w["tnct"], "; ".join(w["errs"])] for w in d["parts"]["wrong"]], money=(5,))
    ws.cell(nxt, 1, "05-1 không có bảo hiểm được trừ").font = font(True, "1F4E78")
    nxt = table(ws, nxt + 1, ["Năm", "Họ và tên", "MST", "CCCD", "Thu nhập chịu thuế", "Thu nhập nơi khác"],
                [[str(x["nam"]), x["ten"], x["mst"], x["cccd"], x["tnct"], x["other"]] for x in d["parts"]["risk"] if x["bk"] == "05-1"], money=(5, 6))
    ws.cell(nxt, 1, "Tài liệu đề nghị cung cấp").font = font(True, "1F4E78")
    table(ws, nxt + 1, ["Tài liệu", "Tình trạng"], [["Cam kết 02/CK-TNCN", "Chưa nhận"],''')
# phần in cuối main: bỏ dòng in chuỗi bằng chứng
s = sub(s, '''    i = order.index("HD01")
    print(openpyxl.load_workbook(DST3)["KQ3"][f"AI{10 + i}"].value)
''', "")
p.write_text(s, encoding="utf-8")
print("da va v4")
