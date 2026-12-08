---
type: reference
provenance: user
origin: javis-learned
created: 2026-12-07
updated: 2026-12-07
---
- File đối chiếu của Thuế TP: `I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026\2. CUNG CAP THONG TIN THUE TINH\DOI CHIEU THUẾ TP\thang 11.xlsx`.
- Người dùng yêu cầu bóc các công văn giao TCS3 Đồng Nai ở trạng thái chưa hoàn thành, đối chiếu với `Bao_cao_cong_van`, rồi báo kết quả cung cấp hồ sơ của Thuế cơ sở 3.
- Cột trạng thái và cột phòng trên file là chữ tự do, nên phải chuẩn hóa số công văn trước khi khớp.
- Sheet `NHAP_HO_SO` để trống số CV ở dòng công ty con, nên phải điền xuôi số CV từ dòng trên rồi mới khớp theo nhóm.
- Thuế TP có thể không gắn chữ TCS3 ở cột phòng cho một số CV lớn (như 34799, 1625), dù TCS3 vẫn còn DN đang mở. Khi đối chiếu phải xét cả các CV này.
