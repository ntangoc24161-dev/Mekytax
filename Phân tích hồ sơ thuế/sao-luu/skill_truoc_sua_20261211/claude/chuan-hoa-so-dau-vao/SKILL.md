---
name: Chuẩn hóa sổ đầu vào
description: "Sắp xếp sổ công ty gửi, lập tệp cấu hình, kiểm đọc, đối khớp; xử lý bố cục phần mềm mới trước Lệnh 1, 2."
group: Tài chính
updated: '2026-12-01'
---
# Chuẩn hóa sổ đầu vào

## Khi nào dùng
- "sắp xếp sổ công ty gửi", "kiểm xem đọc được sổ không", "công ty dùng phần mềm khác", "chuẩn hóa dữ liệu đầu vào", "chạy thử công ty mới".
- Luôn chạy trước Lệnh 1, 2, 3 khi gặp một công ty mới hoặc công ty gửi thêm sổ.
- Không dùng để gộp HĐĐT với bảng kê hay phân tích số: xem `lam-sach-cd1-mst-hoa-don`, `nhat-ky-chung-chuan-hoa`, `phan-tich-ho-so-thue`.

## Quy trình

### 1. Sắp xếp (khi công ty gửi một thư mục chưa phân loại)
- Cây và phân loại theo skill `to-chuc-ho-so-kiem-tra-thue`. Tên tệp thêm năm ở đầu: `2024_So_nhat_ky_chung.xlsx`.
- Xem trước danh sách chuyển; không ghi đè, không xóa; ghi nhật ký `NHAT_KY_CHUYEN_TEP_<ngày>.csv` (đường dẫn cũ, mới, mã băm) để hoàn tác.
- Thư mục nguồn chỉ được chuyển khi cán bộ yêu cầu. Mặc định nguồn là chỉ đọc.

### 2. Lập tệp cấu hình
- Mỗi công ty một `ket-qua/<TEN>_<MST>/cau_hinh_ho_so.json`, chép từ `skills/kiem-tra-cong-ho-so/references/cau_hinh_mau.json`.
- Điền đúng công ty đang làm; không chép tệp của công ty khác mà không thay hết các trường.
- Công ty Thông tư 133: thêm `"che_do": "TT133"`. Chỉ có sổ chi tiết từng tài khoản: khai `so_chi_tiet` (mẫu có `{nam}`, `{tk}`) thay cho `so_cai`.

### 2b. Bảng kê công ty nhiều bố cục
Bảng kê mỗi tháng một sheet (tiêu đề cột đổi giữa các tháng), danh sách hóa đơn kết xuất từ cổng HĐĐT, hoặc tệp tờ khai HTKK tháng (sheet PL 01-1 bán ra, PL 01-2 mua vào): khai `nguon.bang_ke_cty` (một hoặc nhiều mẫu) rồi chạy
```
python skills/chuan-hoa-so-dau-vao/scripts/chuan_hoa_bang_ke.py <cau_hinh_ho_so.json>          # xem trước
python skills/chuan-hoa-so-dau-vao/scripts/chuan_hoa_bang_ke.py <cau_hinh_ho_so.json> --ghi    # ghi
```
Ra `4. KET QUA PHAN TICH/cau-thanh/Bang_ke_cty_chuan_hoa_<MST>_<ver>.xlsx` (sheet Bang_ke_mua_vao, Bang_ke_ban_ra, Tong_thang, Nhat_ky_doc). Khai tệp này vào `nguon.bang_ke`. So tổng bán ra từng năm với tờ khai [34] trước khi dùng.

### 3. Kiểm đọc và đối khớp
```
python skills/chuan-hoa-so-dau-vao/scripts/kiem_doc.py <cau_hinh_ho_so.json>
```
| Trạng thái | Nghĩa | Việc phải làm |
|---|---|---|
| ĐẠT | Đọc được, khớp | Không |
| LỆCH | Đọc được nhưng không khớp | Tìm nguyên nhân; chênh thật thì ghi vào hồ sơ, không sửa số |
| LỖI | Có tệp mà không đọc được | Làm bước 4, chưa phân tích |
| THIẾU | Không có tệp | Đề nghị công ty hoặc kết xuất bổ sung; ghi thiếu nguồn |

Đối khớp gồm: MST tờ khai đúng hồ sơ; nhật ký chung Nợ bằng Có; sổ tài khoản so nhật ký chung; bảng kê so HĐĐT và tờ khai GTGT; tồn kho, công nợ, sổ mua so dòng tổng của chính tệp.

### 4. Gặp bố cục mới (LỖI)
1. Đối chiếu `references/bo-cuc-da-doc.md`; xem 15 dòng đầu và vài dòng cuối của tệp.
2. Thêm nhánh đọc trong `thu_vien.py` hoặc `nkc.py`; nhận ra bố cục theo tiêu đề, không theo tên công ty.
3. Đọc ra 0 dòng hoặc lệch dòng tổng phải báo lỗi, không trả rỗng.
4. Thêm test bằng dữ liệu giả (không đưa tên, MST thật vào test).
5. Chạy lại toàn bộ test và cổng kiểm của công ty đã làm trước; số không đổi mới dùng.
6. Ghi bố cục vào `references/bo-cuc-da-doc.md`. Sao lưu mã trước khi sửa.

### 5. Kết luận trước khi đi tiếp
Báo cho cán bộ: nguồn đọc được, nguồn lệch và vì sao, nguồn thiếu và hệ quả (quy tắc nào sẽ không chạy được). Hỏi kỳ kiểm tra nếu chưa chốt.

## Bẫy
- Đọc ra 0 dòng mà tưởng công ty không có số.
- Dòng cộng, dòng nhóm bị tính như dữ liệu (tồn kho có cả dòng nhóm và dòng tổng).
- Nhật ký chung chỉ ghi ngày, số chứng từ ở dòng đầu bút toán.
- Số chứng từ trùng giữa các người bán: không ghép chỉ theo số.
- Đối khớp một nguồn với chính nó rồi coi là đã kiểm.
- Bảng kê so tờ khai lệch do khác kỳ kê khai: chưa phải sai.
- Sổ chỉ có một tháng mà tên tệp ghi cả năm: xem ngày đầu, ngày cuối và dòng cộng trước khi dùng. Sổ không đủ năm thì bỏ năm đó khỏi `nguon.nkc` (khai dạng {năm: mẫu}), ghi lý do ở `ghi_chu_nguon`, đề nghị bổ sung.
- Tệp NXT mỗi tháng một sheet có thể lẫn sheet năm trước: bộ đọc chỉ lấy sheet đúng năm trong tên tệp và báo tháng thiếu.
- Tệp XML toàn byte 0 (Drive chưa tải về): bộ tìm tệp bỏ qua, tên ghi ở `thu_vien.TEP_HONG`.
- Huy Khang 08/12/2026: `chuan_hoa_bang_ke.py` bỏ qua HTKK 2020-2021 (tiêu đề "Ngày, tháng, năm phát hành", hai dòng gộp lệch), TT80 2022 (tên sheet Excel cắt 31 ký tự, chiều nằm ở ô A2), và tệp `BANGKEMUAVAO`/`BANGKEBANRA` (không có khoảng). Khi gặp bố cục đó: chuyển bảng kê đã gộp sang sheet `Bang_ke_mua_vao`/`Bang_ke_ban_ra` rồi khai `nguon.bang_ke`; không ghi 0.

## Giới hạn
Không tự đọc được mọi phần mềm. Tờ khai GTGT theo tháng đã gộp quý ở `thu_vien.doc_to_khai_gtgt`. Chưa đọc: tệp xuất FoxPro chữ mã VNI (cột sh_ctu, tk_no, tk_co), sổ PDF hoặc ảnh quét (dùng skill OCR trước).

## Kiểm chứng
- `kiem_doc.py` không còn LỖI; báo cáo lưu ở `_kiem/` của hồ sơ.
- `python -m unittest test_kiem_doc` và các test của `kiem-tra-cong-ho-so` đạt.
