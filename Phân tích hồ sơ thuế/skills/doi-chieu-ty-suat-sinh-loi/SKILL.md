---
name: Đối chiếu tỷ suất sinh lợi ngành
description: "So tỷ suất lợi nhuận hoạt động trên doanh thu thuần với bảng ngành Đồng Nai để sàng lọc; không dùng để tính truy thu."
group: Tài chính
updated: '2026-11-30'
---
# Đối chiếu tỷ suất sinh lợi ngành

## Khi nào dùng
- "tỷ suất ngành", "lợi nhuận so với ngành", "DN này lãi thấp bất thường không".
- Trong Giai đoạn 2, bổ sung thông tin cho TN03 (biên lãi gộp) và TN22 (chi phí bán hàng, quản lý).
- Không dùng để ấn định thuế, tính số truy thu hay kết luận khai thiếu.

## Chuẩn bị
1. Doanh thu thuần, giá vốn, chi phí bán hàng, chi phí quản lý của từng năm (BCTC XML của cơ quan thuế theo N01; ngoại lệ theo sổ nguyên tắc).
2. Nhóm ngành (số 1-36): **cán bộ xác định** theo ngành chính đã đăng ký và cơ cấu doanh thu thực tế. Không tự suy từ tên doanh nghiệp. Chưa chắc thì chạy 2 nhóm và nói rõ.

## Cách chạy
```
python scripts/so_sanh.py --liet-ke
python scripts/so_sanh.py --nhom 21 --bctc 2024=<BCTC.xml> --bctc 2025=<BCTC.xml>
python scripts/so_sanh.py --nhom 35 --so 2025=<doanh thu thuần>,<giá vốn>,<CP bán hàng>,<CP quản lý>
python -m unittest test_so_sanh          # chạy trong thư mục scripts
```

## Công thức
Tỷ suất = (Doanh thu thuần - Giá vốn - CP bán hàng - CP quản lý) / Doanh thu thuần.

Không gồm doanh thu, chi phí tài chính và thu nhập, chi phí khác. Công thức suy ra từ tệp dữ liệu `Ty suat tu nam 2014 den nam 2022.xlsx` (khớp 2.999/2.999 dòng đã thử). Tệp bảng của Chi cục **không ghi công thức**; giả định dùng cùng cách tính.

## Nguồn bảng chuẩn (`references/ty-suat-nganh.csv`)
| Mã | Nguồn | Phạm vi |
|---|---|---|
| CCT | Chi cục Thuế KV Biên Hòa - Vĩnh Cửu, `TY SUAT LOI NHUAN 2017-2023.xls` | 36 nhóm, 2020-2023 (cột 2017-2019 trống) |
| VPC | Văn phòng Cục Thuế tỉnh Đồng Nai, sheet `Ty suat VP Cuc` | 29 nhóm, 2014-2023 |

- Cả hai tệp **không có số, ngày văn bản ban hành**: không viện dẫn như căn cứ pháp lý.
- Hai nguồn khác nhau ở 39 trên 116 ô chung (nhiều nhất năm 2022). Luôn nêu cả hai.
- **Chưa có chuẩn 2024, 2025.** Script dùng năm gần nhất và ghi TẠM.
- Cập nhật bảng: `python scripts/trich_bang.py <tệp .xls> <tệp .xlsx>`. Không chép dữ liệu từng doanh nghiệp trong tệp .xlsx vào skill.
- Số liệu nội bộ của cơ quan thuế: không đưa sang `shared-skills` hay kho công khai.

## Quy trình
1. Xác định nhóm ngành, ghi lý do chọn.
2. Chạy script cho từng năm trong kỳ.
3. Đọc nhãn. Mốc 20% và 50% là quy ước sàng lọc của skill, **không phải ngưỡng pháp lý**.
4. Thấp hơn ngành hoặc lỗ: đặt câu hỏi và chỉ hướng kiểm (doanh thu đã ghi đủ chưa; giá vốn so định mức, tồn kho, dở dang; chi phí quản lý, lương; giao dịch liên kết). Mỗi dấu hiệu kèm ít nhất một giải thích hợp pháp có thể có.
5. Ghi vào ghi chú, khối nhận xét module của KQ2.1. **Không tự đổi trạng thái, mức hay số tiền** của quy tắc KQ3 (N08).

## Bẫy
- Lấy lợi nhuận kế toán trước thuế hoặc thuế TNDN phải nộp làm tử số: sai công thức.
- Lấy "doanh thu x tỷ suất ngành trừ số đã khai" làm số truy thu: không đủ căn cứ.
- So doanh nghiệp đa ngành với một nhóm duy nhất; doanh nghiệp mới, tạm ngừng, tái cơ cấu.
- Dùng một nguồn rồi giấu nguồn kia khi hai bên cho kết luận khác nhau.
- Mức phạt, tiền chậm nộp: không tính ở đây; dùng `xu-phat-vphc-thue-hoa-don`.

## Kiểm chứng
- Kết quả ghi đủ: nhóm ngành, lý do chọn, tỷ suất doanh nghiệp, chuẩn của từng nguồn và năm dùng, chữ TẠM nếu có.
- Tính tay lại một năm từ BCTC trước khi đưa vào hồ sơ.
