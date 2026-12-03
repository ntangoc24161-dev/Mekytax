---
name: Nhập số liệu Bảng tính từ báo cáo HĐKD ngành thuế
description: Điền KQKDSXKD từ tờ khai TNDN năm đó, kỳ cuối/lần nộp sau cùng (PL 03-1A); có KQ2.1 thì đổ GTGT và EBITDA.
group: Tài chính
updated: '2026-12-02'
learned_updated: '2026-12-02'
---
# Nhập số liệu Bảng tính từ báo cáo HĐKD ngành thuế

Chiều NHẬP LIỆU đứng trước [[boc-tach-bang-tinh-phan-tich]]: điền sheet `KQKDSXKD` của `Bang tinh.xlsx` từ **tờ khai quyết toán TNDN của từng năm, kỳ cuối cùng** (tờ năm, lần nộp sau cùng: `soLan` cao hơn, bổ sung sau chính thức, `ngayNop` mới hơn). Lấy phụ lục `PLuc_03_1A_TNDN`. Không có tờ khai TNDN năm đó thì mới bù PTDN02, rồi BCTC `NamNay`. Có `KQ2.1_Phan_tich_CQT_*_FINAL.xlsx` thì đổ thêm sheet `GTGT` và `EBITDA`. Điền xong mới chuyển sang skill phân tích để viết DI-01.

## Khi nào dùng

- "bóc tờ khai điền vào bảng tính", "hoàn chỉnh file bảng tính", "nhập số liệu KQKD", "nhập luôn", "bóc tách dữ liệu thiếu từ bctc".
- "nhập GTGT/EBITDA từ KQ2.1", "đổ KQ2 vào Bảng tính".
- Có tờ khai TNDN XML (mẫu 03/TNDN, `maTKhai` 892) trong `1.1. To khai XML` hoặc bản NNT cung cấp; thiếu thì mới lấy `PTDN02_*.xlsx`.
- Cần dựng số liệu nhiều năm cho một MST trước khi tính tỷ lệ và chọn chuyên đề kiểm tra.
- Không dùng để tạo phôi hay đổ CDKT từ PTDN01 (đó là `tao-bang-tinh-tu-ptdn`).

## Chuẩn bị

1. Thư mục vụ đã có `0. BIEN BAN\Bang tinh.xlsx`, header `F5/F6/F7` đúng vụ (skill `tao-bang-tinh-tu-ptdn`). Chưa có phôi thì dừng, không nhập đè lên mẫu chung `1. TD\BIEN BAN\Bang tinh.xlsx`.
2. Xác định MST, tên NNT, thời kỳ user đã chốt. MST chưa có trên sổ thì không lấy kỳ của vụ kế hoạch khác.
3. Backup trước khi ghi: `Bang tinh_backup_before_nhap_YYYYMMDD_HHMMSS.xlsx` trong cùng `0. BIEN BAN\`.
4. Nguồn:

| Sheet đích | Nguồn chính | Nguồn bù |
| :--- | :--- | :--- |
| `KQKDSXKD` | Tờ khai TNDN năm đó, kỳ cuối / lần nộp sau cùng, phụ lục 03-1A | Không có TNDN thì PTDN02, rồi BCTC `NamNay`. Cấm lấy `NamTruoc` |
| `GTGT` | `KQ2.1_*_FINAL.xlsx` sheet `KQ2_Doi_chieu_GTGT` | Quý không có tờ khai để trống, không ghi 0 giả |
| `EBITDA` | `KQ2.1_*_FINAL.xlsx` sheet `KQ2_EBITDA_Phan_tich` | Giữ đúng số KQ2.1 dù lệch `KQKDSXKD` |

## Cách chạy

1. Với mỗi năm trong kỳ: chọn tờ khai TNDN năm đó (`kyKKhai` đúng năm, tờ năm không lấy quý). Kỳ cuối = `soLan` cao nhất, `loaiTKhai` B (bổ sung) thắng C khi soLan cao hơn, `ngayNop` mới hơn. Hash/số trùng thì ưu tiên bản `1.1. To khai XML` của CQT.
2. Đọc `PLuc_03_1A_TNDN`. Không có TNDN năm đó mới đọc PTDN02. PTDN02 xuất TMS hay bị openpyxl `data_only` trống vì inline string: parse XML thô của xlsx. Đã gặp `NHat vinh-PTDN02_20260524183525.xlsx` và `DAI HUY HOANG-PTDN02_20260524182807.xlsx` ngày 09/11/2026.
3. Ghi `Bang tinh.xlsx` bằng openpyxl hoặc Excel COM. Không sửa file nguồn TNDN, PTDN02, BCTC, KQ2.1.
4. Đọc năm ở hàng 11 của `KQKDSXKD` để lập `năm -> cột`. Không giả định cột cố định.

## Quy trình

### A. Đọc tờ khai TNDN (kỳ cuối) rồi PTDN02 nếu thiếu

Phụ lục 03-1A TT80 map sang KQKDSXKD:

| 03-1A | Chỉ tiêu | KQKDSXKD |
| :---: | :--- | :---: |
| 04 | Doanh thu bán hàng và cung cấp dịch vụ | 01 |
| 08 | Các khoản giảm trừ doanh thu | 02 |
| 04 trừ 08 | Doanh thu thuần | 10 |
| 13 | Giá vốn hàng bán | 11 |
| DT thuần trừ GV | Lợi nhuận gộp | 20 |
| 10 | Doanh thu hoạt động tài chính | 21 |
| 16 | Chi phí tài chính | 22 |
| 17 | Trong đó: chi phí lãi vay | 23 |
| 14 | Chi phí bán hàng | 25 |
| 15 | Chi phí quản lý doanh nghiệp | 26 |
| 18 | Lợi nhuận thuần từ HĐKD | 30 |
| 19 | Thu nhập khác | 31 |
| 20 | Chi phí khác | 32 |
| 21 | Lợi nhuận khác | 40 |
| 22 | Tổng lợi nhuận kế toán trước thuế | 50 |

Tờ chính 03/TNDN (`CTieuTKhaiChinh`) map tiếp:

| Tờ 03 | Chỉ tiêu | KQKDSXKD |
| :---: | :--- | :---: |
| E | Thuế TNDN phải nộp | 51 |
| B1 | Điều chỉnh tăng lợi nhuận | 70 |
| B8 | Điều chỉnh giảm lợi nhuận | 71 |

Mã 52 (thuế TNDN hoãn lại): lấy BCTC `NamNay` ct52; không có thì 0. Mã 60 = 50 - 51 - 52 (công thức). Không lấy BCTC ct51/ct60 thay E; hai số có thể lệch (vụ Thành Sen 2024: E = 5.019.754, BCTC ct51 = 22.290.554). Không lấy BCTC ct70/ct71 (EPS) thay B1/B8.

Khi không có TNDN XML, đọc PTDN02:

- Hàng 5-8: kỳ, MST, tên NNT, cơ quan thuế. Đối chiếu đúng MST.
- Hàng 10: tên chỉ tiêu cột 4, mã chỉ tiêu cột 8.
- Hàng 11: năm rải theo cột, có cột trống xen kẽ.
- Từ hàng 12: mỗi chỉ tiêu 2 hàng. Chỉ lấy hàng có STT dạng `000001` và mã ở cột 8. Bỏ hàng % Dọc/Ngang.
- Giá trị thường là chuỗi có dấu phẩy (`205,622,500.00`). Parse về số rồi mới ghi.

Map PTDN02 theo mã, không theo vị trí dòng:

| Mã nguồn | Chỉ tiêu | Ghi vào KQKDSXKD |
| :---: | :--- | :--- |
| 01 | Doanh thu bán hàng và cung cấp dịch vụ | 01 |
| 02 | Các khoản giảm trừ doanh thu | 02 |
| 10 | Doanh thu thuần | 10 |
| 11 | Giá vốn hàng bán | 11 |
| 20 | Lợi nhuận gộp | 20 |
| 21 | Doanh thu hoạt động tài chính | 21 |
| 22 | Chi phí tài chính | 22 |
| 23 | Trong đó: chi phí lãi vay | 23 |
| 24 | Chi phí quản lý kinh doanh (gộp, form cũ) | 26; mã 25 = 0 nếu không tách được CP bán hàng. Có `TMBCTC_*.xlsx` mục 6 thì tách: a) CPQLDN → 26, b) CPBH → 25; tổng 25+26 phải bằng mã 24 |
| 25 | Chi phí bán hàng (khi PTDN có tách) | 25 |
| 26 | Chi phí quản lý doanh nghiệp | 26 |
| 30 | Lợi nhuận thuần từ HĐKD | 30 |
| 31 | Thu nhập khác | 31 |
| 32 | Chi phí khác | 32 |
| 40 | Lợi nhuận khác | 40 |
| 50 | Tổng lợi nhuận kế toán trước thuế | 50 |
| 51 | Chi phí thuế TNDN hiện hành | 51 |
| 52 | Chi phí thuế TNDN hoãn lại | 52 (không có thì 0) |
| 60 | Lợi nhuận sau thuế | 60 |

Sửa mã `20` trên phôi nếu ô mã bị hỏng thành `0`.

### B. Sheet KQKDSXKD

1. Nếu `KQKDSXKD!F5:F7` là công thức trỏ `CDKT`, không ghi đè bằng chữ. Header vụ đã nằm ở `CDKT!F5:F7`.
2. Ghi số thô (đồng) đúng cột năm theo mã. Xóa số công ty mẫu còn sót ở năm ngoài kỳ.
3. Không có TNDN năm đó, hoặc năm PTDN trống/toàn 0 trong khi DN có hoạt động: không ghi 0 giả. Thứ tự bù: PTDN02, rồi BCTC XML chỉ lấy con của `NamNay` trong `PL_KQHDSXKD`; không có cả hai thì để trống, tô đỏ, ghi "chưa có dữ liệu".
4. Chỉ tiêu phụ lục bù không có: để trống và xóa công thức mẫu còn sót ở ô đó. Vụ Nhất Vinh năm 2025 còn sót công thức mẫu ở mã 30; mã 22/23/30/31/32/40 để trống vì phụ lục không có.
5. Giữ đúng số nguồn. Không tự hòa khi các mã trên cùng nguồn lệch nhau (vụ Nhất Vinh 2025: mã 01 = 10.162.614.641, mã 10 = 7.898.994.937).
6. Phôi thiếu cột của một năm nằm trong kỳ user chốt (vụ Nhất Vinh, phôi nhảy 2019 sang 2021): được chèn cột năm đó, rồi sửa tham chiếu công thức từ hàng 34 trở đi cho đúng năm. Không bàn giao khi công thức còn trỏ cột cũ. Năm ngoài kỳ mà phôi không có cột (vụ Đại Huy Hoàng, năm 2020): không tự chèn, nói rõ năm chưa ghi.
7. Báo rõ từng năm lấy TNDN 03-1A (file, soLan, ngayNop), PTDN02 hay BCTC `NamNay`.

### C. Sheet GTGT (khi có KQ2.1 FINAL)

1. Mở `KQ2_Doi_chieu_GTGT` Phần I.
2. Khối năm trên Bảng tính: `Năm 2022` khoảng hàng 92, `2023` khoảng 106, `2024` khoảng 120, `2025` khoảng 134.
3. Map cột nhập, giữ công thức F/G/H/J nếu có: E doanh thu chịu 8%/10%; I thuế đầu ra 8%/10%; K giá trị mua vào; L thuế đầu vào được khấu trừ; M/N điều chỉnh giảm/tăng; O nộp vãng lai; P đề nghị hoàn.
4. Quý không có tờ khai để trống. Xóa số quý mẫu của công ty cũ trong các khối năm thuộc kỳ trước khi đổ số mới.

### D. Sheet EBITDA

1. Đổi header cột năm cho khớp kỳ, kể cả cột Tổng.
2. Có `KQ2_EBITDA_Phan_tich` thì copy STT 1-9 từ sheet đó.
3. Không có sheet EBITDA trên KQ2.1: bóc phần thiếu từ BCTC kỳ cuối năm đó (`NamNay` / `SoCuoiNam`). Khấu hao = `|CDKT ct223 SoCuoiNam - SoDauNam|`. Lãi tiền gửi = KQKD ct21 khi thuyết minh không tách. Lãi vay giữ mã 23 trên `KQKDSXKD`. Khoản công ty đã loại trừ: BCTC không có chỉ tiêu này; TNDN B2/B8 = 0 thì ghi 0.
4. Lãi vay trên EBITDA khác mã 22/23 của `KQKDSXKD`: giữ đúng nguồn từng sheet và nói rõ lệch, không tự hòa.

### E. Bàn giao

Nêu đường dẫn `0. BIEN BAN\Bang tinh.xlsx`, nguồn từng năm, năm chưa ghi, và ô để trống vì không có nguồn. Chưa có `KQ2.1_*_FINAL` thì nói rõ GTGT và EBITDA chưa đổ. Bước sau, khi user yêu cầu, là [[boc-tach-bang-tinh-phan-tich]].

## Bẫy

- openpyxl `data_only` đọc PTDN02 xuất TMS ra toàn ô trống vì inline string. Parse XML thô trước khi kết luận file không có số.
- Lấy nhầm hàng % Dọc/Ngang làm sai cả cột. Khóa hàng có mã cột 8 và STT.
- Lấy `NamTruoc` ghi trùng số năm trước vào năm hiện tại (đã xảy ra vụ TT Biên Hòa 2025).
- Form cũ chỉ có mã 24: đổ sang mã 26, mã 25 = 0. Không để trống cả 25 và 26. Nếu có thuyết minh BCTC (`TMBCTC_*.xlsx` mục 6 Chi phí quản lý kinh doanh) thì tách 25/26, không để 25 = 0. Cột "Kỳ trước" của file năm N chỉ dùng để tách năm N-1 khi năm đó đã có mã 24 gộp khớp tổng; không lấy `NamTruoc` của `PL_KQHDSXKD` làm số năm N.
- Chèn cột năm làm lệch công thức từ hàng 34 trở đi. Sửa tham chiếu trước khi bàn giao.
- Ô năm bù còn công thức mẫu (mã 30 và các mã phụ lục không có). Xóa công thức, để trống, không ghi 0 giả.
- Không tự sửa số nguồn lệch nội bộ (giá vốn quá nhỏ so với doanh thu, mã 01 khác mã 10, mã 23 = 0 trong khi mã 22 có số). Giữ số và nêu trong bàn giao.
- Đổ GTGT/EBITDA từ bản KQ2 không phải `*_FINAL` sẽ lệch tờ khai mới nhất. Không có file FINAL thì bỏ hai sheet này, trừ khi user bảo đổ từ bản v2 đang có: đổ rồi ghi rõ không phải FINAL.
- File nhân bản còn header hoặc số công ty mẫu: đổi `F5/F6/F7` và xóa số ngoài kỳ trước khi bàn giao.
- Phôi GTGT hay bị ghi cứng 0 vào G/H quý 2-4, tổng năm sau SUM nhầm sang tháng năm trước, R của T12 trỏ sai hàng. Trước khi bàn giao phải khôi phục F/G/H/J/Q/R và sửa SUM về đúng khối năm.
- KQ2.1 v2 có thể không có sheet `KQ2_EBITDA_Phan_tich`. Phần thiếu lấy BCTC kỳ cuối: khấu hao từ CDKT 223, lãi tiền gửi từ KQKD ct21. LCTT ct02 chỉ dùng khi báo cáo phương pháp gián tiếp; form trực tiếp ct02 là dòng tiền chi, không phải khấu hao.
- Không nhầm mã 51 với BCTC ct51, không nhầm 70/71 với EPS. 51 = E, 70 = B1, 71 = B8 trên tờ chính 03/TNDN.

## Kiểm chứng

- `KQKDSXKD!F6` = MST vụ; `F7` = tên NNT vụ; không còn tên công ty mẫu.
- Mỗi năm trong kỳ có mã 01/10/11/26/50 hoặc đã ghi rõ năm và mã nào thiếu nguồn.
- Năm lấy TNDN: đối chiếu mã 01 với 03-1A `[04]`, mã 50 với `[22]`. Năm bù BCTC: đối chiếu mã 10 hoặc mã 50 với `NamNay`.
- Sau khi chèn cột năm: công thức từ hàng 34 trỏ đúng cột năm, không còn `#REF!` hay lệch năm.
- Ô không có nguồn không còn công thức mẫu và không bị ghi 0 giả.
- `GTGT`: quý có số trên KQ2.1 FINAL đã vào đúng khối năm; quý trống vẫn trống.
- `EBITDA`: header năm đúng kỳ; dòng 1 và dòng lãi vay khớp KQ2.1.
- Có file backup `_before_nhap_` trong `0. BIEN BAN\`.

## Lịch sử (tự học)
- [2026-11-09] Vụ Nông sản Lưu Hoài Anh (MST 3603057410): PTDN mã 24 gộp nên lần nhập đầu ghi 25 = 0. `TMBCTC_2025` mục 6 tách được CPBH/CPQLDN năm 2025 (Kỳ này) và 2024 (Kỳ trước, tổng khớp mã 24). Không có TMBCTC 2022-2023 nên hai năm đó giữ 25 = 0.
- [2026-11-09] Batch 09/11/2026 làm theo skill cũ bị thiếu ba bước. openpyxl data_only đọc trống PTDN02 Nhật Vinh và Đại Huy Hoàng vì inline string, phải parse XML thô. Chèn cột 2020 trên KQKDSXKD Nhật Vinh làm lệch công thức từ hàng 34. Năm 2025 Nhật Vinh không có BCTC XML nên bù QTT 03-1A, và mã 30 còn sót công thức mẫu.
- [2026-12-02] User chốt nguồn mới: KQKDSXKD lấy tờ khai TNDN năm đó, kỳ cuối/lần nộp sau cùng (PL 03-1A), không còn lấy PTDN02 làm nguồn chính. Vụ Thành Sen MST 3603403068: 2024 `Y2024-L01` (B, soLan=1, nộp 16/09/2026), 2025 `Y2025-L01`.
- [2026-12-02] User sửa: mã 51/70/71 vẫn có trên tờ 03/TNDN (E, B1, B8), không để trống. Thành Sen 2024 E = 5.019.754, B1 = 7.133.884, B8 = 0. EBITDA thiếu thì bóc BCTC kỳ cuối (khấu hao 223, lãi gửi ct21).
- [2026-12-02] Thành Sen: user bảo đổ GTGT/EBITDA từ `KQ2.1_*_v2.xlsx` (không FINAL). Sheet `KQ2_Doi_chieu_GTGT` có Q1-Q4 2024-2025, T05-T12 trống vì DN nộp quý. Không có `KQ2_EBITDA_Phan_tich` trên v2/KQ2.2/KQ3. Phôi GTGT phải sửa G/H công thức, tổng 2025 `SUM(B135:B146)`, R năm = R quý 4.
