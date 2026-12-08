# Báo cáo dồn cột KQKDSXKD 2020 giữa 2019 và 2021

Ngày chạy: 08/12/2026 14:55.
Sao lưu: `Bang tinh_backup_before_don_cot_20261208_145552.xlsx`.

Trước: 2014 2015 2016 2017 2018 2019 2021 2022 2023 2024 2025 2020
Sau:    2014 2015 2016 2017 2018 2019 2020 2021 2022 2023 2024 2025
N12 (2020 DT) = 6,805,467,250; S12 (2025 DT) = 8,092,488,397; N30 (2020.70) = 13,375,328.

## So sánh DThu, đã sửa

- C8: None → =KQKDSXKD!N12 (2020 doanh thu, trước thiếu)
- F8: None → =C8-D8+E8 (2020 DT TNDN cùng hàng)
- H8: None → =G8-F8 (2020 chênh lệch GTGT-TNDN)
- J8: None → =I8-H8 (2020 chênh lệch HĐĐT)
- C9: =KQKDSXKD!N12 → =KQKDSXKD!O12 (2021 DT)
- F9: =C9-D8+E8 → =C9-D9+E9 (cùng hàng, trước lấy D8/E8)
- H9: =G8-F9 → =G9-F9 (cùng hàng, trước G8-F9)
- J9: =I8-H9 → =I9-H9 (cùng hàng, trước I8-H9)
- C10: =KQKDSXKD!O12 → =KQKDSXKD!P12 (2022 DT)
- D10: None → =KQKDSXKD!P13 (2022 giảm trừ, trước thiếu)
- E10: None → =KQKD!K14 (2022 thu nhập khác, trước thiếu)
- F10: =C10-D9+E9 → =C10-D10+E10 (cùng hàng, trước D9/E9)
- J10: =I9-H10 → =I10-H10 (cùng hàng, trước I9-H10)
- C11: =KQKDSXKD!P12 → =KQKDSXKD!Q12 (2023 DT)
- D11: =KQKDSXKD!P13 → =KQKDSXKD!Q13 (2023 giảm trừ)
- E11: =KQKD!K14 → =KQKD!L14 (2023 thu nhập khác)
- C12: =KQKDSXKD!Q12 → =KQKDSXKD!R12 (2024 DT)
- D12: =KQKDSXKD!Q13 → =KQKDSXKD!R13 (2024 giảm trừ)
- E12: =KQKD!L14 → =KQKD!M14 (2024 thu nhập khác)
- C13: =KQKD!M3 → =KQKDSXKD!S12 (2025 DT, trước KQKD!M3)
- D13: =KQKDSXKD!R13 → =KQKDSXKD!S13 (2025 giảm trừ)
- E13: =KQKD!M14 → =KQKD!N14 (2025 thu nhập khác)

## KQKD

- Cột C-N = `KQKDSXKD!H-S`. Sau dồn cột, năm trên KQKD là 2014-2025 liên tục, không đổi chữ công thức.
- Hàng 2 (tiêu đề năm) I2==KQKDSXKD!N11, N2==KQKDSXKD!S11 (sẽ ra 2020 và 2025 khi Excel tính).
- Hàng 18 điều chỉnh tăng/giảm đã trỏ N30-S30 nên nhận chỉ tiêu 70 vừa điền.
