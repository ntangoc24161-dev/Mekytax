# Báo cáo điền CDKT và lập EBITDA 2020-2025 - Thanh Thanh Phương 3600840461

Ngày chạy: 08/12/2026 15:41 (Asia/Ho_Chi_Minh).
Sao lưu: `Bang tinh_backup_before_cdkt_ebitda_20261208_154110.xlsx`.
Nguồn: XML BCTC SoCuoiNam / KQKD NamNay / LCTT. Không viết từ PHOI.
Không sửa KQKDSXKD 2015-2019, không sửa DTCHEP, không viết sheet `CĐKT `.

## BCTC hiệu lực

- 2020: `BCTC 20120200000659949 2020 ch.xml` loai=C lan=0 LCTT=GT
- 2021: `BCTC 20120210000729771 2021 ch.xml` loai=C lan=0 LCTT=GT
- 2022: `BCTC 20120220000808647 2022 ch.xml` loai=C lan=0 LCTT=GT
- 2023: `BCTC 20120230000926232 2023 ch.xml` loai=C lan=0 LCTT=TTT
- 2024: `BCTC 20120240000959485 2024 ch.xml` loai=C lan=0 LCTT=TTT
- 2025: `BCTC 20120250000996560 2025 ch.xml` loai=C lan=0 LCTT=TTT

## CDKT

- F5: `Từ năm 2021 đến năm 2025` → `Từ năm 2020 đến năm 2025`.
Năm trước (J-O): 2021 2022 2023 2024 None 2025
- Đã tách 50 vùng gộp M:N để cột N nhận năm 2024.
Năm sau (J-O): 2020 2021 2022 2023 2024 2025

### Đối chiếu CDKT với BCTC SoCuoiNam

- 2020 `BCTC 20120200000659949 2020 ch.xml`: khớp 47 chỉ tiêu map TT200→CDKT.
- 2021 `BCTC 20120210000729771 2021 ch.xml`: khớp 47 chỉ tiêu map TT200→CDKT.
- 2022 `BCTC 20120220000808647 2022 ch.xml`: khớp 47 chỉ tiêu map TT200→CDKT.
- 2023 `BCTC 20120230000926232 2023 ch.xml`: khớp 47 chỉ tiêu map TT200→CDKT.
- 2024 `BCTC 20120240000959485 2024 ch.xml`: khớp 47 chỉ tiêu map TT200→CDKT.
- 2025 `BCTC 20120250000996560 2025 ch.xml`: khớp 47 chỉ tiêu map TT200→CDKT.

### Số 2020 vừa điền (SoCuoiNam)

- 110 Tiền: 1,631,965,989
- 130 Phải thu: 505,240,004
- 140 HTK: 1,614,549,809
- 150 TSCĐ: 995,603,671 (TT200 220)
- 200 Tổng TS: 4,904,400,227
- 300 Nợ: 4,545,773,458 (vay 316 = TT200 320 = 3,000,000,000)
- 400 VCSH: 358,626,769
- 417 LNST: -1,041,373,231
- 500 Tổng NV: 4,904,400,227
Không có lệch CDKT 2020-2025 so với BCTC SoCuoiNam (map hiện hành).

### EBITDA 2020-2025

- 2020: khấu hao = 40,413,086 (LCTT gián tiếp (PL_LCTTGT) ct02 · BCTC 20120200000659949 2020 ch.xml)
- 2021: khấu hao = 105,915,280 (LCTT gián tiếp (PL_LCTTGT) ct02 · BCTC 20120210000729771 2021 ch.xml)
- 2022: khấu hao = 129,123,588 (LCTT gián tiếp (PL_LCTTGT) ct02 · BCTC 20120220000808647 2022 ch.xml)
- 2023: khấu hao = 133,174,092 (Biến động HM 223 (NG 222 không đổi 1,053,241,272) · BCTC 20120230000926232 2023 ch.xml)
  LCTT trực tiếp không có dòng khấu hao; lấy delta HM vì không thanh lý.
- 2024: khấu hao = 133,174,092 (Biến động HM 223 (NG 222 không đổi 1,053,241,272) · BCTC 20120240000959485 2024 ch.xml)
  LCTT trực tiếp không có dòng khấu hao; lấy delta HM vì không thanh lý.
- 2025: khấu hao = trống (LCTT TTT không có ct02 khấu hao)
  NG 222 đầu 1053241272.0 cuối 36454545.0; HM 223 đầu -522570108.0 cuối -20252520.0. Có thanh lý/điều chuyển TSCĐ nên không dùng delta HM.
- LN HĐKD / lãi vay / lãi TG: công thức `KQKDSXKD!N-S` hàng 22 / 19 / 17 (mã 30 / 23 / 21). Cần Excel tính lại.
- Hàng 8 'Công ty đã loại trừ': để trống, không ghi 0 giả.

## Sheet `CĐKT ` (không sửa lượt này)

- Tên sheet: ['CĐKT ']. Năm header hiện 2018 / 2020-2024, cột 2020 trống, thiếu 2025.
- Identity H5-H8 = `KQKDSXKD!F5..F8`. Muốn điền sheet này thì dặn thêm.

## Việc chưa làm

- DTCHEP vẫn chữ cột cũ sau dồn KQKDSXKD (không đụng lượt này).
- Excel chưa tính công thức EBITDA / KQKD / So sánh DThu.
- Khấu hao 2025 để trống (thiếu nguồn).
