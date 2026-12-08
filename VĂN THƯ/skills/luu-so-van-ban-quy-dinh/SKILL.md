---
name: Lưu trữ và vào sổ văn bản quy định
description: "Đọc OCR số hiệu, ngày ký văn bản quy định/chỉ đạo thuế, lưu theo cây 5- QUY DINH/Năm/Thang MM và ghi sổ Excel kèm link mở file."
group: Vận hành
updated: '2026-12-06'
---

# Lưu trữ và vào sổ văn bản quy định

## Khi nào dùng

- Có công văn hướng dẫn chính sách thuế, văn bản quy định pháp luật hoặc công văn chỉ đạo kế hoạch/nghiệp vụ mới (từ hộp thư `VAN THU`, người dùng gửi trong chat hoặc chỉ định đường dẫn).
- Người dùng nhắn: "lưu văn bản quy định này", "vào sổ quy định", "cập nhật sổ theo dõi văn bản chỉ đạo".

## Chuẩn bị

- **Thư mục gốc lưu trữ:** `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\5- QUY DINH`
- **File sổ theo dõi:** `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\So_theo_doi_van_ban_quy_dinh.xlsx` (sheet `SO_THEO_DOI_QUY_DINH`, dòng tiêu đề cột tại dòng 4, dữ liệu bắt đầu từ dòng 5).
- **Công cụ đọc số hiệu/ngày ký:** PyMuPDF (`fitz`) kết hợp MCP `ocr` của **PaddleOCR** (`PP-OCRv6`).

## Quy trình

1. **Trích xuất đủ 4 trường thông tin bắt buộc:**
   - Đọc lớp text của văn bản để lấy `Cơ quan ban hành` và `Trích yếu nội dung` (tóm tắt 1 câu rõ trọng tâm, kèm mốc hạn hoặc chỉ tiêu chính nếu có).
   - Kiểm tra `Số công văn / văn bản` và `Ngày ban hành` (`DD/MM/YYYY`): nếu trên lớp text bị khuyết dạng `Số: /DON-...` hoặc `ngày   tháng   năm` do đóng dấu chữ ký số dạng ảnh / Signature Widget, cắt ảnh vùng đầu trang 1 (header) và chạy MCP `ocr` để đọc chính xác số và ngày ký. Không tự đoán ngày theo tên file.

2. **Tạo cây thư mục `Năm\Thang MM` và lưu file:**
   - Từ `Ngày ban hành` (`DD/MM/YYYY`), xác định `<Năm>` (4 chữ số, ví dụ `2026`) và `Thang <MM>` (2 chữ số có số 0 đứng đầu cho tháng 1-9, ví dụ `Thang 03`, `Thang 11`, `Thang 12`).
   - Tạo thư mục đích nếu chưa có: `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\5- QUY DINH\<Năm>\Thang <MM>`.
   - Sao chép văn bản vào thư mục đích, kiểm tra khớp 100% mã MD5. Nếu văn bản lấy từ hộp thư tạm `VAN THU` thì xóa bản gốc sau khi đã khớp MD5; nếu người dùng chỉ gửi file lẻ từ nơi khác mà không yêu cầu di chuyển thì hỏi hoặc giữ nguyên bản gốc tùy lệnh.

3. **Kiểm trùng và ghi nối tiếp vào sổ Excel:**
   - Mở `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\So_theo_doi_van_ban_quy_dinh.xlsx` bằng `openpyxl`.
   - Kiểm tra cột B (`Số công văn / văn bản`): nếu cùng số công văn và cùng ngày ban hành đã có trong sổ thì không ghi trùng dòng mới (chỉ cập nhật lại đường dẫn nếu file đổi chỗ).
   - Nếu chưa có, xác định dòng trống kế tiếp `r = ws.max_row + 1`, tính `STT` tiếp theo và điền đủ 6 cột:
     - **Cột A (`STT`):** số thứ tự tăng dần (1, 2, 3...).
     - **Cột B (`Số công văn / văn bản`):** ví dụ `26570/DON-NVDTPC`.
     - **Cột C (`Ngày ban hành`):** định dạng `DD/MM/YYYY`, ví dụ `03/12/2026`.
     - **Cột D (`Cơ quan ban hành`):** ví dụ `Thuế thành phố Đồng Nai`.
     - **Cột E (`Trích yếu nội dung`):** trích yếu ngắn gọn kèm hạn hoàn thành chính (nếu có).
     - **Cột F (`Nơi lưu văn bản`):** ghi đường dẫn tương đối từ gốc công tác kiểm tra dạng `5- QUY DINH\<Năm>\Thang <MM>\<Tên file>` và gắn `hyperlink` trỏ thẳng tới đường dẫn tuyệt đối của file để bấm mở trực tiếp trong Excel.
   - Sao chép chuẩn định dạng (font Times New Roman / Arial hiện hữu của dòng liền trước, căn giữa STT và Ngày, `wrap_text=True` cho Trích yếu và Nơi lưu, kẻ khung `thin` đủ 6 cột; riêng ô cột F chữ xanh gạch chân cho hyperlink). Lưu lại workbook.

4. **Dọn ảnh tạm và báo cáo:**
   - Xóa ảnh cắt header tạm (nếu có).
   - Báo lại dòng vừa cập nhật gồm: `STT`, `Số CV`, `Ngày`, `Trích yếu` và đường dẫn lưu trữ.

## Bẫy

- Lấy ngày hiện tại thay cho ngày ký trên văn bản, làm xếp sai thư mục `Năm\Thang <MM>`. Phải luôn căn cứ theo **ngày ban hành ghi trên văn bản**.
- Bỏ sót số hiệu/ngày tháng nằm trong ảnh con dấu hoặc Signature Widget của PDF ký điện tử.
- Lưu nhầm file sổ vào bên trong `5- QUY DINH\`: file sổ chuẩn nằm ở thư mục gốc `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\So_theo_doi_van_ban_quy_dinh.xlsx`.
- File Excel đang mở trên máy người dùng gây lỗi `PermissionError` khi lưu: báo rõ để người dùng đóng file sổ Excel rồi ghi lại, không tạo bản sao sổ khác tên.

## Kiểm chứng

- Văn bản nằm đúng thư mục `5- QUY DINH\<Năm>\Thang <MM>` theo ngày ban hành và khớp 100% mã MD5.
- Dòng mới trong `So_theo_doi_van_ban_quy_dinh.xlsx` có đủ 6 cột, không trùng số hiệu, giữ đúng định dạng bảng và có hyperlink mở trực tiếp được file.
