"""Ghi tệp kiểm lại Q12 cho v7, README bộ chính thức, lưu script bản cuối; in khác biệt v6-v7."""
import shutil
from pathlib import Path
import openpyxl
import build_kq22 as k
import build_kq3 as b3

D = Path(__file__).parent
OUT = k.OUT

rows = [
    ["TT01", "68 cụm; 15.333.885.758", "68 cụm; 15.333.885.758 (từ bảng kê gốc)", "Khớp", "Nếu tính từ HĐĐT gốc: 73 cụm; 14.432.327.750. Nên đối chiếu hai danh sách khi yêu cầu chứng từ"],
    ["TN05", "13.269.845.828", "[140] 12.270.250.807 + [240] 999.595.021 từ BCTC công ty", "Khớp", "Theo bản BCTC công ty (cán bộ chốt)"],
    ["KH02", "2.944.444.944", "Mua mã vật tư 15.210.311.864 trừ dòng tổng nhập kho 12.265.866.920", "Khớp", "Mới chạy ở v7"],
    ["LD03", "1.775.827.763", "21 người trên 05-2 bản bổ sung 2024 không khấu trừ", "Khớp", ""],
    ["TN18", "20 phiếu; 845.690.478", "Từ sổ quỹ gốc: 23 phiếu; 1.834.030.478", "Khớp phần mua hàng; có khoản cần xem",
     "3 phiếu ngoài danh sách: PC0298 chi lương 900.000.000 ghi thẳng TK 6421; PC0190 mua dịch vụ 28.160.000 (TK 811); NVK00031 lệ phí trước bạ 60.180.000. Cán bộ quyết định có đưa vào không"],
    ["GT04", "525.703.645", "Tổng |HĐĐT gốc - [23] tờ khai lần cao nhất| 8 quý", "Khớp", ""],
    ["GT15", "440.524.831", "[43] > 0 cả 8 quý; [43] Q4/2025 = 440.524.831; [42] = 0", "Khớp", ""],
    ["GT06", "270.270.056", "10 tháng lệch, bảng kê gốc so Nợ TK 133", "Khớp", ""],
    ["DT02", "180.065.741", "Không kiểm lại độc lập: phép ghép hợp đồng chỉ có một cách tính", "CHƯA KIỂM ĐỘC LẬP", "Cần cán bộ đối chiếu 4 dòng chưa ghép và các mã hợp đồng gần giống"],
    ["HD04", "65,25%; 22.953.489.911", "Top-5 từ HĐĐT gốc: 22.953.489.911; 65,26% (179 NCC)", "Khớp", "Chênh 0,01 điểm do 3 dòng chỉ có trên bảng kê"],
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Kiem_lai_Q12_v7"
b3.title(ws, "KIỂM LẠI PHÁT HIỆN ĐIỂM CAO CỦA KQ3 v7 TỪ TỆP GỐC (Q12) - MST 3603403068 - kỳ 2024-2025",
         "Đọc thẳng HĐĐT, bảng kê, tờ khai XML, BCTC, sổ quỹ, báo cáo tồn kho; không đọc các sheet IN và KQ. Sổ cái dùng chung bộ đọc với lúc lập KQ.")
b3.table(ws, 4, ["Quy tắc", "Số ở KQ3 v7", "Kết quả kiểm lại", "Đánh giá", "Ghi chú"], rows, (10, 28, 62, 28, 90))
wb.save(OUT / "KQ3_Kiem_lai_Q12_v7_3603403068_2024-2025.xlsx")

(OUT / "DOC_TRUOC.md").write_text("""# Hồ sơ THÀNH SEN 3603403068, kỳ 2024-2025

Bộ trong thư mục này là **bộ chính thức** (cán bộ chốt 30/11/2026).

- Bản hiện hành: KQ1.1-KQ1.3, KQ2.1, KQ2.2 (v2, sửa tại chỗ) và 3 tệp KQ3 **v7**. KQ3 v2-v6 là lịch sử, không dùng.
- Kiểm lại phát hiện điểm cao: `KQ3_Kiem_lai_Q12_v7_...xlsx`.
- Bộ ở thư mục `4. KET QUA PHAN TICH` trên ổ G: là bản tham khảo cũ, số liệu khác; không sửa, không dùng để kết luận.
- Nguyên tắc đã chốt cho hồ sơ này: BCTC 2025 dùng bản công ty ký 15/09/2026; nhà cung cấp mua vào chỉ so sheet F0.
- `_script/`: mã đã dùng. Là mã làm việc theo hồ sơ này, chưa phải công cụ dùng chung. Nhiều tệp sửa dữ liệu tại chỗ và chỉ chạy MỘT lần; đọc đầu tệp trước khi chạy.
""", encoding="utf-8")

# ---- lưu script bản cuối ----
root, dst = D.parent, OUT / "_script"
(dst / "gd2").mkdir(parents=True, exist_ok=True)
(dst / "xls2xlsx").mkdir(exist_ok=True)
n = 0
for src, to, pats in ((root, dst, ("*.py", "*.ps1")), (D, dst / "gd2", ("*.py", "*.ps1", "*.json", "*.bak")), (root / "xls2xlsx", dst / "xls2xlsx", ("*.xlsx",))):
    for pat in pats:
        for p in src.glob(pat):
            shutil.copy2(p, to / p.name)
            n += 1
fixed = 0
for p in list(dst.glob("*.py")) + list((dst / "gd2").glob("*.py")):
    s = p.read_text(encoding="utf-8")
    old = f'SCR = Path(r"{root}")'
    if old in s:
        new = "SCR = Path(__file__).resolve().parent.parent" if p.parent.name == "gd2" else "SCR = Path(__file__).resolve().parent"
        p.write_text(s.replace(old, new), encoding="utf-8")
        fixed += 1
print("luu script:", n, "tep | sua duong dan:", fixed)

a = openpyxl.load_workbook(OUT / "KQ3_Ket_luan_danh_gia_3603403068_2024-2025_v6.xlsx", read_only=True, data_only=True)["KQ3"]
b = openpyxl.load_workbook(OUT / "KQ3_Ket_luan_danh_gia_3603403068_2024-2025_v7.xlsx", read_only=True, data_only=True)["KQ3"]
old = {r[3]: r for r in a.iter_rows(min_row=10, values_only=True) if r[3]}
for r in b.iter_rows(min_row=10, values_only=True):
    if not r[3]:
        continue
    o = old[r[3]]
    if (o[14], o[15], o[17], o[19], o[21]) != (r[14], r[15], r[17], r[19], r[21]):
        print(r[3], "|", o[14], o[17], o[19], o[21], "->", r[14], r[17], r[19], r[21])
