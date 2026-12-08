---
name: Phân loại và dọn hộp thư VAN THU
description: "Quét hộp thư VAN THU, lọc bản trùng MD5, đọc OCR xác định nội dung và chuyển file về đúng 7 nhánh đích đã chốt an toàn."
group: Vận hành
updated: '2026-12-06'
---

# Phân loại và dọn hộp thư VAN THU

## Khi nào dùng

- Người dùng nhắn: "dọn hộp thư Văn thư", "sắp xếp file trong thư mục VAN THU", "phân loại công văn mới trong VAN THU".
- Hộp thư đến có file PDF, ảnh scan hoặc Word mới cần đọc nội dung và chuyển về đúng nhánh lưu trữ mà không cần hỏi lại các loại đã chốt.

## Chuẩn bị

- **Hộp thư nguồn:** `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA\VAN THU`
- **Thư mục gốc (`{GỐC}`):** `G:\Other computers\My Laptop\1. CONG TAC KIEM TRA`
- **Bảng map nguồn sự thật:** `wiki/Map loại việc công tác kiểm tra.md`
- **Công cụ OCR:** PyMuPDF (`fitz`) trích lớp chữ có sẵn + MCP `ocr` của thẻ **PaddleOCR** (`PP-OCRv6`) để đọc trang scan hoặc ảnh cắt vùng con dấu số hiệu/ngày ký ở đầu trang 1.

## Quy trình

1. **Liệt kê và kiểm mã MD5 chống trùng:**
   - Quét toàn bộ file trong `{GỐC}\VAN THU` và tính mã MD5 từng file.
   - Nếu có các bản trùng 100% mã MD5 ngay trong `VAN THU` (như `(1).pdf`, `- Copy.pdf`) hoặc trùng 100% mã MD5 với bản đã nằm sẵn tại đúng thư mục đích: giữ 1 bản ở đích và xóa bản dư trong `VAN THU`.

2. **Đọc nội dung thực tế (cấm đoán theo tên file):**
   - Dùng PyMuPDF kiểm tra lớp text của từng PDF.
   - Nếu PDF là bản scan (`0 text`) hoặc phần `Số: ...` và `ngày ... tháng ... năm ...` nằm trong ảnh chữ ký số / con dấu nên bị khuyết: xuất ảnh PNG trang scan hoặc cắt vùng đầu trang 1 (header) ra thư mục tạm, gọi MCP `ocr` (`output_mode=simple`) để lấy chính xác số công văn, ngày ban hành, cơ quan ban hành và trích yếu.
   - **Không** chạy `PP-StructureV3` cho cả tập PDF dài trên CPU khi chỉ đọc để phân loại.

3. **Ánh xạ về 7 nhánh đích đã chốt:**

| Loại văn bản (xác định qua nội dung đã đọc) | Thư mục đích | Xử lý đặc thù |
|---|---|---|
| Cảnh báo rủi ro HĐĐT / CBRR / CVRR mới | `{GỐC}\2- HOA DON\1. XU LY RUI RO\00_SO THEO DOI & BAO CAO\HO SO MOI` | Chuyển thẳng file vào `HO SO MOI`. |
| Công an chuyển đến, CV phối hợp cung cấp thông tin CSĐT, CV trả lời CA | `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\1. CUNG CAP CONG AN NAM 2026\0. CV MOI` | Đi theo cặp nếu có cả CV chỉ đạo của Thuế TP Đồng Nai lẫn bản scan CV gốc của Cơ quan CSĐT. |
| Quyết định kiểm tra / giám sát công ty đã ký điện tử hoặc đóng dấu | `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD\<Thư mục DN>\0. BIEN BAN` | Nếu chưa có thư mục DN trong `1. TD` thì đặt ở `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\1. TD`. Nếu trong `0. BIEN BAN` đã có file dự thảo cùng tên chưa số/chưa ký (dung lượng nhỏ hơn, khác MD5), đổi tên file cũ thêm hậu tố `_backup_chua_ky.pdf` trước khi chép bản ký số vào. |
| TB mời cung cấp thông tin KHBS (`TB_Moi_CCTT_*`) | `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Bo sung\THONG BAO MOI` | Cất cạnh bản Word cùng đợt. |
| TB mời giải trình chuyên đề trường công lập (`TB_Moi_Giai_Trinh_*` + tên trường) | `{GỐC}\1- KIEM TRA\1. KIEM TRA TAI TRU SO NNT\2026\Ke hoach nam\Chuyên de truong cong lap` | Cất cạnh bản Word cùng đợt. |
| Công văn DN giải trình thuế TNCN / phản ánh thu nhập NLĐ / eTax Mobile | `{GỐC}\3- BAO CAO\4. ETAX MOBLIE\2026` | Chuyển vào thư mục năm tương ứng. |
| Văn bản hướng dẫn chính sách thuế, quy định, chỉ đạo nghiệp vụ / kế hoạch | `{GỐC}\5- QUY DINH\<Năm>\Thang <MM>` | Áp dụng quy trình của skill `luu-so-van-ban-quy-dinh`: tạo thư mục năm/tháng theo ngày ký và ghi dòng mới kèm link vào `{GỐC}\So_theo_doi_van_ban_quy_dinh.xlsx`. |

4. **Di chuyển an toàn và dọn dẹp:**
   - Sao chép file sang thư mục đích, tính lại mã MD5 tại đích.
   - Chỉ khi mã MD5 ở đích khớp 100% với file gốc mới xóa file trong `VAN THU`.
   - Xóa sạch các ảnh cắt tạm phục vụ OCR.
   - Với file thuộc loại mới chưa có trong bảng trên (hoặc hồ sơ mơ hồ): **giữ nguyên tại `VAN THU`** và hỏi lại người dùng tối đa 1-3 câu ngắn.

5. **Báo cáo gọn:**
   - Mở đầu bằng tổng số file đã chuyển và trạng thái còn lại của `VAN THU`.
   - Nhóm danh sách file đã chuyển theo từng thư mục đích kèm số hiệu/trích yếu 1 dòng.

## Bẫy

- Đoán loại việc qua tên file: ví dụ `5347_signed.pdf` tưởng là Quyết định công ty nhưng mở đọc là CV cảnh báo rủi ro; hoặc `6872.pdf`, `6967.pdf` là số đến của bản scan yêu cầu Công an. Luôn đọc nội dung trước khi chuyển.
- Ghi đè mất bản PDF nháp chưa ký trong `0. BIEN BAN`: luôn kiểm tra kích thước và MD5; khác MD5 thì đổi tên bản cũ thành `*_backup_chua_ky.pdf` rồi mới chép bản đã ký.
- Đẩy nhầm CBRR vào `03_BAN HANH CANH BAO RUI RO` hoặc đẩy nhầm hồ sơ Công an vào nhánh `2- HOA DON\...\01_HO SO CONG AN CHUYEN DEN` cũ.
- Bỏ sót việc ghi sổ `So_theo_doi_van_ban_quy_dinh.xlsx` khi chuyển văn bản chỉ đạo/quy định vào `5- QUY DINH`.

## Kiểm chứng

- Mọi file chuyển đi đều khớp 100% mã MD5 giữa nguồn và đích trước khi xóa nguồn.
- Không còn file trùng hoặc ảnh tạm OCR sót lại; các file thuộc 7 nhánh chuẩn được xếp sạch mà không phải hỏi lại đường dẫn.
