import re, openpyxl
from collections import Counter
BR = r"D:/SECOND BRAIN/javis-os/brains/Phân tích hồ sơ thuế"
F = f"{BR}/ket-qua/KQ1.3_Danh_gia_ho_so_3603698904_2020-2025_v1.xlsx"
STATUS = {
 "IN01":"Đủ","IN02":"Đủ","IN03":"Đủ","IN04":"Một phần","IN05":"Đủ","IN06":"Đủ","IN07":"Đủ",
 "IN08":"Một phần","IN09":"Một phần","IN10":"Một phần","IN11":"Một phần","IN12":"Thiếu",
 "IN13":"Một phần","IN14":"Một phần"}
NOTE = {
 "IN04":"Thiếu BCTC 2025 (chỉ có 2020–2024)",
 "IN08":"Sổ kế toán 2.1 chưa đủ kỳ/chưa nạp; cần kiểm tra TK 632",
 "IN09":"Kho/giá thành 2.2 chỉ 2020–2024",
 "IN10":"Chi tiền mặt TK 1111 mới ở sổ 2.1, chưa nạp từng phiếu",
 "IN11":"Sao kê ngân hàng 2.3 chỉ 2021–2024",
 "IN12":"Không có phụ lục GDLK trong hồ sơ",
 "IN13":"Có TK 511, chưa thấy TK 632",
 "IN14":"Chỉ có 2 file TMS (PTDN01/02)"}
wb = openpyxl.load_workbook(F)
ws = wb["KQ1_Kha_nang_phan_tich"]
def expand(s):
    out=set()
    for part in re.split(r"[,;]", s):
        part=part.strip()
        mm=re.match(r"IN(\d+)\s*[–-]\s*IN(\d+)", part)
        if mm:
            for k in range(int(mm.group(1)), int(mm.group(2))+1): out.add(f"IN{k:02d}")
        else:
            for x in re.findall(r"IN\d+", part): out.add(x)
    return sorted(out)
cnt=Counter(); rows=[]
for r in range(10, 90):
    code=ws.cell(r,1).value
    if not code: continue
    ins=expand(str(ws.cell(r,4).value or ""))
    st=[STATUS.get(i,"Chưa xác định") for i in ins]
    if "Thiếu" in st: res="Bị chặn"
    elif "Chưa xác định" in st or not ins: res="Chưa xác định"
    elif "Một phần" in st: res="Chạy một phần"
    else: res="Chạy ngay"
    miss=[i for i in ins if STATUS.get(i) in ("Thiếu","Một phần")]
    if code in ("GT14","GT15"): pass
    ws.cell(r,8,res)
    ws.cell(r,9,"—" if res=="Chạy ngay" else ("Bản BCTC/sổ/GDLK theo IN còn thiếu" if miss else "—"))
    ws.cell(r,10,", ".join(f"{i} ({STATUS[i]})" for i in miss) if miss else "—")
    ws.cell(r,11," ; ".join(NOTE[i] for i in miss) if miss else "Không thiếu nguồn")
    for c in range(8,12): ws.cell(r,c).font=openpyxl.styles.Font(name="Times New Roman")
    cnt[res]+=1; rows.append((code,res,ins))
wb.save(F)
print(sum(cnt.values()), dict(cnt))
print("Bi chan:", [c for c,r,_ in rows if r=="Bị chặn"])
print("Chua xac dinh:", [c for c,r,_ in rows if r=="Chưa xác định"])
