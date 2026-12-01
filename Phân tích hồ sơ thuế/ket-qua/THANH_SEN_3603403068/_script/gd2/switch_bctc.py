"""Chuyển số BCTC 2025 trong KQ2.2 v2 sang bản công ty cung cấp (ký 15/09/2026) theo lệnh cán bộ."""
import shutil
import openpyxl
import note_bctc_read as n

DST = n.DST
new, d_new = n.read("2.")
old, d_old = n.read("1.")
vn = n.vn

shutil.copy2(DST, n.SCR / "KQ2.2_truoc_khi_doi_ban.xlsx")
wb = openpyxl.load_workbook(DST)
wk, wg = wb["KQ2_Kho_Gia_thanh"], wb["KQ2_Gia_thanh_va_Dinh_muc"]
assert wk["E35"].value in (old["ct140"], new["ct140"])
assert wg["C22"].value in (old["ct11"], new["ct11"])
wk["E35"].value = new["ct140"]
wg["C22"].value = new["ct11"]
wg["F22"].value = new["ct20"]
head = (f"BCTC 2025 theo bản công ty cung cấp (ký {d_new}), cán bộ chỉ định ngày 30/11/2026. "
        f"Bản trong dữ liệu cơ quan thuế (ký {d_old}) khác: ")
wk["J35"].value = (head + f"HTK [140] = {vn(old['ct140'])}. Chưa thấy bản mới trong dữ liệu cơ quan thuế, cần tra tình trạng nộp. "
                   f"Công thức mẫu chỉ cộng 152+155; tồn dở dang TK 154 = {vn(12270250807)} bằng HTK [140] nên chênh ở cột F là do công thức.")
wg["J22"].value = (head + f"giá vốn [11] = {vn(old['ct11'])}, lãi gộp [20] = {vn(old['ct20'])}. Chưa thấy bản mới trong dữ liệu cơ quan thuế, "
                   "cần tra tình trạng nộp. Cột B lấy phát sinh Nợ TK 632 sổ cái.")
wb.save(DST)
print("da doi: HTK", vn(new["ct140"]), "| gia von", vn(new["ct11"]), "| lai gop", vn(new["ct20"]))
