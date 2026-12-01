"""Cập nhật cờ HD02 trong KQ2.1 và vá bộ dựng KQ3 (v5)."""
import shutil
from pathlib import Path
import openpyxl
import build_kq22 as k
import ncc_status as st

D = Path(__file__).parent
KQ21 = k.OUT / "KQ2.1_Phan_tich_CQT_3603403068_2024-2025_v2.xlsx"
with open(KQ21, "r+b"):
    pass
shutil.copy2(KQ21, D / "KQ2.1_truoc_HD02.xlsx")
sup, _, _ = st.compute()
have = [s for s in sup.values() if s["status"]]
miss = [s for s in sup.values() if not s["status"]]
changed = [s for s in have if s["status"] != st.ACTIVE]
nodate = [s for s in changed if not s["eff"]]
after = [s for s in have if s["n_after"]]

wb = openpyxl.load_workbook(KQ21)
ws, th = wb["KQ2_NCC_mua_vao"], wb["KQ2_Tong_hop_co"]
b = next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith("B. Chi tiết mã số thuế"))
first = b + 3
last = first
while isinstance(ws.cell(last + 1, 1).value, int):
    last += 1
assert str(th["D14"].value) == "HD02", th["D14"].value
th["C14"] = "HĐ lập từ ngày nhà cung cấp đổi trạng thái đăng ký thuế (danh bạ 3.2)"
th["E14"] = "Số NCC có HĐ lập từ ngày đổi trạng thái > 0"
th["F14"] = len(have) - len(nodate)
th["G14"] = f'=COUNTIF(KQ2_NCC_mua_vao!$F${first}:$F${last},">0")'
th["H14"] = len(miss) + len(nodate)
wb.save(KQ21)
print("HD02: NCC danh gia", len(have) - len(nodate), "| khac 'dang hoat dong'", len(changed), "| khong co ngay", len(nodate),
      "| khong co trong danh ba", len(miss), "| co HD sau ngay doi", len(after), "| bang chi tiet dong", first, last)

# ---------- vá bộ dựng KQ3 ----------
p = D / "kq3_data.py"
s = p.read_text(encoding="utf-8")
if "ncc_status" not in s:
    s = s.replace("import tncn_data\n", "import tncn_data\nimport ncc_status\n", 1)
    s = s.replace('    d["tncn"] = tncn_data.collect()\n', '    d["tncn"] = tncn_data.collect()\n    d["status"] = ncc_status.compute()[0]\n', 1)
    p.write_text(s, encoding="utf-8")

p = D / "build_kq3.py"
s = p.read_text(encoding="utf-8")
(D / "build_kq3_v4.py.bak").write_text(s, encoding="utf-8")


def sub(old, new):
    global s
    assert old in s, "khong thay: " + old[:80]
    s = s.replace(old, new, 1)


sub('SUF3 = SUF.replace("_v2.", "_v4.")', 'SUF3 = SUF.replace("_v2.", "_v5.")')
sub("OLD3 = OUT / f\"KQ3_Ket_luan_danh_gia_{SUF.replace('_v2.', '_v3.')}\"", "OLD3 = OUT / f\"KQ3_Ket_luan_danh_gia_{SUF.replace('_v2.', '_v4.')}\"")
s = s.replace("với bản v3", "với bản v4").replace('"Đổi so v3: "', '"Đổi so v4: "').replace('"Không đổi so v3"', '"Không đổi so v4"')
sub('"A4": "v4"', '"A4": "v5"')
a = s.index('    add("HD02", NODATA')
z = s.index("\n", a)
s = s[:a] + '''    stt = d["status"]
    have = [x for x in stt.values() if x["status"]]
    odd = [x for x in have if x["status"] != "NNT đang hoạt động"]
    late = [x for x in have if x["n_after"]]
    add("HD02", RUN, bool(late), label="Sơ bộ", A="NCC có HĐ lập từ ngày đổi trạng thái đăng ký thuế", Av=len(late),
        B="NCC không còn ở trạng thái đang hoạt động (giá trị mua)", Bv=f"{len(odd)} NCC; {vn(sum(x['gt'] for x in odd))}",
        thr="Ngày HĐ từ ngày đổi trạng thái trở đi", tax="GTGT", V=sum(x["gt_after"] for x in late),
        src=f"{K21}, KQ2_NCC_mua_vao mục IV; danh bạ trạng thái NNT thư mục 3.2 (25/11/2026)",
        note=f"Đã xét {len(have)} NCC; {len(stt) - len(have)} đối tượng không có trong danh bạ. Danh bạ ghi trạng thái lúc tải, không phải lịch sử tại ngày lập HĐ")''' + s[z:]
sub('Av="IN06, IN12, ĐKKD NCC, sao kê NH, tờ khai TNCN quý"', 'Av="IN06, IN12, sao kê NH, tờ khai TNCN quý"')
sub('add("HD05", NODATA, missing="Ngày cấp MST của NCC")',
    'add("HD05", NOIMPL, missing="Chưa đưa ngày đăng ký trong danh bạ vào phép tính NCC mới thành lập")')
a = s.index('    ws = S["2_NCC_DKKD_bat_thuong"]')
z = s.index('    ws = S["3_Ty_le_gia_von"]')
s = s[:a] + '''    ws = S["2_NCC_DKKD_bat_thuong"]
    title(ws, f"NHÀ CUNG CẤP KHÔNG CÒN Ở TRẠNG THÁI ĐANG HOẠT ĐỘNG - {head}",
          "Danh bạ trạng thái NNT thư mục 3.2 (25/11/2026). Gồm cả trạng thái đã chấm dứt hiệu lực MST.")
    odd = sorted((x for x in d["status"].values() if x["status"] and x["status"] != "NNT đang hoạt động"), key=lambda x: -x["gt"])
    table(ws, 4, ["MST", "Tên nhà cung cấp", "Trạng thái", "Ngày đổi trạng thái", "Giá trị mua 2024-2025", "Thuế GTGT", "Số HĐ lập từ ngày đó", "Giải trình của NNT"],
          [[x["mst"], x["ten"], x["status"], x["eff"], x["gt"], x["thue"], x["n_after"], None] for x in odd], (16, 56, 52, 16, 18, 15, 14, 34), money=(5, 6, 7))

''' + s[z:]
p.write_text(s, encoding="utf-8")

p = D / "add_status.py"
s = p.read_text(encoding="utf-8")
s = s.replace('Giai_trinh_Chi_tiet_3603403068_2024-2025_v4.xlsx', 'Giai_trinh_Chi_tiet_3603403068_2024-2025_v5.xlsx')
s = s.replace('for p in (KQ21, KQG):\n', 'for p in (KQG,):\n').replace('for path, sheet, number in ((KQ21, "KQ2_NCC_mua_vao", "IV. "), (KQG, "1_NCC_F0_CanhBao", "")):',
                                                              'for path, sheet, number in ((KQG, "1_NCC_F0_CanhBao", ""),):')
(D / "add_status_v5.py").write_text(s, encoding="utf-8")
print("da va bo dung KQ3 v5")
