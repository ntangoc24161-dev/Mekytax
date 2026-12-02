---
name: Cổng kiểm hồ sơ thuế
description: "Chạy cổng kiểm tự động trên tệp gốc và kết quả KQ trước khi giao: tổng, ghép hóa đơn, công nợ, kho, chuẩn vàng."
group: Tài chính
updated: '2026-11-30'
---
# Cổng kiểm hồ sơ thuế

## Khi nào dùng
- Sau khi lập hoặc sửa KQ1, KQ2, KQ3, trước khi giao.
- "kiểm hồ sơ", "chạy cổng kiểm", "số có khớp nguồn không", "sửa script xong thử lại".
- Khi nhận dữ liệu mới của doanh nghiệp: chạy trước khi phân tích để biết nguồn có đọc đúng không.

## Chuẩn bị
1. Một tệp `cau_hinh_ho_so.json` đặt trong thư mục kết quả của hồ sơ. Chép từ `references/cau_hinh_mau.json` rồi sửa MST, kỳ, đường dẫn, mẫu tên tệp, bí danh, tên tệp KQ.
2. Python có `openpyxl`, `xlrd`.
3. Mẫu tên tệp dùng `*`; `{nam}` được thay bằng từng năm. Mẫu khớp hai tệp thì cổng báo lỗi, phải ghi rõ hơn.

## Cách chạy
```
python scripts/kiem.py "<đường dẫn>/cau_hinh_ho_so.json"
python scripts/kiem.py "<đường dẫn>/cau_hinh_ho_so.json" --chot-chuan
python -m unittest test_thu_vien        # chạy trong thư mục scripts, mỗi khi sửa thu_vien.py
```
Thoát mã 1 khi có LỖI. Báo cáo ghi vào `_kiem/` cạnh tệp kết quả. Script chỉ đọc nguồn.

## Các cổng
| Mã | Kiểm gì | Khi không đạt |
|---|---|---|
| C01, C02 | HĐĐT trùng khóa; hóa đơn không có giá chưa thuế | Trùng là LỖI |
| C03 | HĐĐT theo quý so tờ khai [34], [23] bản bổ sung cao nhất | CẢNH BÁO |
| C04 | Bảng kê so HĐĐT: thiếu, ghi nhầm số, lệch tiền | CẢNH BÁO |
| C05, C06 | Công nợ chi tiết so sổ cái, BCTC; đối tượng không ghép được hóa đơn | Lệch là LỖI |
| C07 | Xuất nhập tồn so TK kho; tồn đầu so tồn cuối năm trước | Lệch là LỖI |
| C08 | Sổ chi tiết mua hàng so dòng tổng | Lệch là LỖI |
| C09, C10 | Ô lỗi công thức; đủ quy tắc KQ3 có trạng thái | LỖI |
| C11 | KQ3 so chuẩn vàng | Khác là LỖI |

## Quy trình
1. Chạy cổng. Có LỖI: sửa nguyên nhân rồi chạy lại, không giao.
2. Đọc từng CẢNH BÁO, ghi cách xử lý (là phát hiện, là lỗi dữ liệu, hay bỏ qua có lý do).
3. Đối chiếu số trong KQ với số cổng kiểm tính lại (C03, C04). Chênh thì tìm nguyên nhân trước khi giao.
4. Cán bộ chấp nhận kết quả rồi mới `--chot-chuan`. Chuẩn vàng chỉ chứng minh số **không đổi**, không chứng minh số **đúng**.
5. C11 khác sau khi cố ý đổi quy tắc hoặc dữ liệu: giải thích từng quy tắc khác, rồi chốt lại.

## Bẫy
- BỎ QUA nghĩa là chưa kiểm, không phải đạt. Nêu rõ khi báo cáo.
- Chuyên đề chưa có cổng: TNCN, 511/632, tiền mặt, trạng thái người bán, giá thành. Vẫn phải kiểm tay.
- Thư viện đọc theo mẫu xuất của phần mềm kế toán đã gặp (MISA). Phần mềm khác có thể đọc sai mà không báo; xem số dòng ở mỗi cổng có hợp lý không.
- `thu_muc_ho_so` là nguồn gốc, không được ghi vào đó.

## Kiểm chứng
- Hồ sơ mẫu: một hồ sơ đã rà soát trong brain, có `cau_hinh_ho_so.json` và `chuan_vang.json`.
- Sau mỗi lần sửa thư viện: chạy unit test, rồi chạy cổng trên hồ sơ mẫu, không được phát sinh LỖI.
- Nguyên tắc đã chốt: `skills/phan-tich-ho-so-thue/so-nguyen-tac.md`.
