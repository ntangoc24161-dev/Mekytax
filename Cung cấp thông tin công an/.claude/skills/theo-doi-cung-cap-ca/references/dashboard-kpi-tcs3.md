# KPI DASHBOARD - chốt số dư 01/12/2026

File sống: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\Bao_cao_cong_van.xlsx`.
Sửa KPI bằng Excel COM (`win32com`), giữ 2 biểu đồ. Không dùng openpyxl ghi cả workbook.

## Mốc cắt

Trước 01/12/2026: công văn giữ cách đếm cũ mọi CQT (`AM`+năm). Công ty theo mốc mới: chỉ TCS3 theo dòng (`BC`).

Từ 01/12/2026: công văn khi **có ít nhất 1 DN TCS3** (`BD`/`BE`); công ty vẫn TCS3 theo dòng (`BC`).

Cột mốc theo năm-tháng `AP`/`AQ` (không dùng `DATE()` hay cột `AI`):

- `BF` `TRUOC_MOC` = 1 khi năm < 2026, hoặc năm 2026 và tháng < 12
- `BG` `TU_MOC` = 1 khi năm > 2026, hoặc năm 2026 và tháng >= 12
- Dòng trống năm (`AP` rỗng) tính vào trước mốc

Phạm vi TCS3 từ mốc: tổ chức KT1/KT2/KT3 (kể cả `1`/`2`/`3`, QLDN 1, QL1) và hộ/cá nhân (đội HKD/QLHKD, hoặc tên/MST hộ trên tổ TCS3). Không lấy CQT khác, LPX2/LPX4, Tổ KT trống, `[CHƯA XÁC ĐỊNH]`, sheet `XL KET LUAN`.

## Cột ẩn TCS3

- `BA` `TCS3_NHOM` = `TO_CHUC` hoặc `HKD`
- `BB` cờ MST duy nhất
- `BC` `TCS3_OK` = 1 khi `BA` là TO_CHUC hoặc HKD
- `BD` `CV_CO_TCS3` = 1 ở dòng đầu nhóm nếu có ít nhất 1 dòng cùng số CV (`AE`) thỏa `AT=1` và `BC=1`
- `BE` `CV_CO_TCS3_NAM` = giống `BD` nhưng dùng `AU` (bỏ lọc Tháng/Tuần) cho bảng tháng

Không xét dòng đầu nhóm (`AM` + `BC` của dòng đầu) khi đếm công văn từ mốc. Dòng đầu có thể là CQT khác / Tổ KT trống, các dòng sau vẫn là DN TCS3.

## Công thức ô tổng

- `TỔNG CÔNG VĂN` (A9) = `SUMIFS(AM, AT=1, BF=1) + SUMIFS(BD, BG=1)`
- `TỔNG CÔNG TY TCS3` (G9) = `COUNTIFS(AT=1, BC=1, BF=1) + COUNTIFS(AT=1, BC=1, BG=1)` (đếm theo dòng TCS3)
- `TỔ CHỨC TCS3` / `HKD TCS3` (M9 / R9) = MST duy nhất (`BB`) theo nhóm `BA`

Đối chiếu 01/12/2026 18:07: A9 = **218**, G9 = **482**, M9 = **374**, R9 = **10**. Tháng 12 chưa có hồ sơ.

## Bảng tháng, thẻ trạng thái, pie

Công văn: trước mốc `AM`/`AU`/`AO` + `BF`; từ mốc `BE`/`BD` + `BG`.

Công ty / thẻ trạng thái / pie: luôn TCS3 theo dòng (`BC`).

Tồn = Mới + Đang xử lý. Hoàn thành = Đã hoàn thành + Đang trình ký + Không xử lý. Tạm ngưng không vào Tồn / Hoàn thành.

Cột Công ty/MST trên bảng tháng đếm **theo dòng**: một MST ở 3 công văn đếm 3.

## Bẫy

- Không dùng `DATE(2026,12,1)` trên file này: Excel tiếng Việt lấy dấu phẩy làm thập phân.
- Không cắt mốc bằng cột `AI`: COM đọc datetime thành rỗng dù `AP`/`AQ` có số.
- Không đổi A9 về `SUM(BD)` hay `SUMIFS(AM, AT=1, BC=1)`: cách đó làm mất số dư 218.
- VPS chỉ ghi cột `A`–`Z`. Không đụng `AE`–`BG` và sheet `DASHBOARD`.
- Số 218 là tổng công văn mọi CQT năm 2026 trước mốc. Số công ty TCS3 theo dòng là 482, không phải 701 mọi CQT.
