# Khóa khớp số công văn và 6 nhóm lệch

Dùng cùng skill `doi-chieu-cong-van-thue-tp`. Không tự chạy.

## Khóa số

1. Lấy số hiệu thô (cột B file TP; cột C sổ sau khi điền xuôi).
2. Bỏ khoảng trắng đầu/cuối.
3. Khóa chính = dãy **3 đến 6 chữ số liên tiếp đầu tiên** sau khi bỏ tiền tố chữ (`C`, `CV`).
   - `19981/CV-CSHS-Đ3` và `19981/CV-CSHS(Đ3)` -> `19981`
   - `1752/YC-ANĐT-Đ2` -> `1752`
   - `C46027/CSKT-Đ7` -> `46027`
4. Khóa phụ (nếu cần) = số CV Thuế TP / `DON-KTr1` (cột F sổ, cột F file TP là số đến). Không dùng khóa phụ để ghi đè khóa chính.
5. Số gần: cùng độ dài, khác đúng 1 chữ số (46028 vs 46027). Gắn nhãn `số gần, cần anh chốt`. Không gộp thành một vụ.

## Điền xuôi sổ `NHAP_HO_SO`

Cột nhóm chỉ có ở dòng đầu: C SỐ CV, D NGÀY CV, E CƠ QUAN, F SỐ CV THUẾ TP, G NGÀY CV ĐẾN, H trích yếu, I số công ty.

Dòng con: MST (J) trở đi. Trước khi khớp, copy xuống số CV / ngày / cơ quan / số CV Thuế TP từ dòng trên cho đến hết nhóm.

## TCS3 trên sổ

- Tổ KT (cột M) thuộc `KT1`, `KT2`, `KT3` (chấp nhận `1`, `2`, `3`).
- Không lấy CQT khác, LPX2/LPX4, Tổ trống, `[CHƯA XÁC ĐỊNH]`, sheet `XL KET LUAN`.
- Đang mở: cột O là `Mới`, `Đang xử lý`, `Đang trình ký`.
- Đã xong phía sổ: `Đã hoàn thành`, `Không xử lý`. `Tạm ngưng` ghi riêng, không trộn vào tồn/HT khi báo KPI DASHBOARD.

## Sáu nhóm lệch (file TP vs sổ)

| Nhóm | Điều kiện | Việc |
| --- | --- | --- |
| 1. Còn mở hai phía | TP gắn TCS3 (hoặc CV nằm trên file TP) và sổ còn DN TCS3 đang mở | Đôn đốc tổ; ưu tiên 1 nếu quá hạn |
| 2. TP ghi thiếu, sổ đã xong | TP còn chữ thiếu TCS3 / chưa trả lời; sổ `Đã hoàn thành` | Báo Thuế TP cập nhật file theo dõi |
| 3. Sổ xong, TP chưa ghi VB trả lời | Sổ HT; ô trạng thái/VB trả lời TP không có số CV TCS3 | Báo Thuế TP ghi nhận |
| 4. Khớp đã xong | TP đã ghi TCS3 trả lời; sổ HT | Không đôn đốc; ghi nhận đã khớp |
| 5. TP gắn TCS3, sổ không có DN TCS3 | Cá nhân TNCN, chưa ghi sổ, hoặc DN vắng | Tách: TNCN (không đôn đốc tổ); chưa ghi sổ (đề xuất ghi, không tự ghi); DN vắng (rà folder) |
| 6. TP không gắn TCS3, sổ còn mở | CV lớn trên file tháng, cột phòng để trống / ghi TCS khác | Vẫn đưa vào đôn đốc; ưu tiên 1 khi số DN mở lớn |

Lần Tháng 11 (07/12/2026, số lịch sử): nhóm 1 gồm 19981, 1752, C46027; nhóm 2 = 28826; nhóm 5 gồm 1124, 6017, 677, 31832, 10051, 2552; nhóm 6 = 34799 (23 DN trình ký), 1625 (23 DN đang xử lý). Chạy kỳ mới thì đếm lại, không dùng các số này như số sống.

## Việc cần làm trên dòng đôn đốc

- `Mới` -> phân công / in phiếu (KT1) hoặc gửi Zalo (KT2/KT3), skill `in-phan-cong-kt1` / `gui-phan-cong-zalo-kt23`
- `Đang xử lý` + quá hạn -> đôn cán bộ / nhóm trên cột N
- `Đang trình ký` -> theo dõi ký, không đôn soạn lại
- Có trên file TP, chưa trên sổ -> đề xuất ghi sổ, chờ lệnh
---
