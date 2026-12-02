---
type: business
provenance: source
origin: javis-learned
created: 2026-11-02
updated: 2026-12-01
source: chat 2026-12-01 (d5f44ef4)
---
Sheet `DASHBOARD` trong file `Bao_cao_cong_van.xlsx` tự động cập nhật số liệu theo dữ liệu từ sheet `NHAP_HO_SO`.

- Cơ chế: Có khoảng 235 ô công thức (`SUMIFS`, `COUNTIFS`, `SUM`, `IF`, `INDEX`...) kéo dữ liệu trực tiếp từ `NHAP_HO_SO`.
- Cột hỗ trợ: Sheet `NHAP_HO_SO` có các cột ẩn `AM`–`AU` (`CV_FIRST`, `CV_TRẠNG_THAI`, `CV_NAM`, `CV_THANG`, `LOC_KPI`...), `BA`–`BE` (`TCS3_NHOM`, `TCS3_MST_FIRST`, `TCS3_OK`, `CV_CO_TCS3`, `CV_CO_TCS3_NAM`) và `BF`–`BG` (`TRUOC_MOC`, `TU_MOC` theo `AP`/`AQ`) để Dashboard tổng hợp và lọc.
- Các sheet `TAM_NGUNG`, `HET_TAM_NGUNG`, `DANH_SACH_LOC`, `DANH_MUC` chỉ đóng vai trò liên kết (hyperlink), không cung cấp số liệu tổng hợp lên Dashboard.
- Chốt 01/12/2026: công văn giữ số dư cũ mọi CQT (A9=218); từ 01/12 CV khi có ít nhất 1 DN TCS3 (`BD`/`BE`). Công ty theo mốc mới = 482 dòng TCS3 (`BC`). Không cắt mốc bằng `DATE()` hay cột `AI`.
- Ô `TỔNG CÔNG VĂN` (A9) = `SUMIFS(AM, AT=1, BF=1) + SUMIFS(BD, BG=1)`. Ô `TỔNG CÔNG TY TCS3` (G9) = `COUNTIFS(AT=1, BC=1, BF=1) + COUNTIFS(AT=1, BC=1, BG=1)`. `TỔ CHỨC TCS3` / `HKD TCS3` (M9/R9) vẫn MST duy nhất. Bảng tháng cột Công ty/MST đếm theo dòng TCS3.
- Hai ô KPI `TỔ CHỨC TCS3` (M8:P10) và `HKD TCS3` (R8:U10) đếm MST duy nhất theo bộ lọc Năm/Tháng/Tuần/Tổ/Cán bộ/Trạng thái. Tổ chức = KT1/KT2/KT3 (kể cả 1/2/3, QLDN 1, QL1). HKD = đội HKD/QLHKD, hoặc tên/MST hộ-cá nhân trên tổ TCS3. Không lấy `XL KET LUAN`. Ghi sổ vẫn dùng Excel COM.
