---
type: wiki
status: active
tags: [wiki]
origin: javis-learned
created: 2026-11-30
updated: 2026-11-30
source: [[conversations/2026-11-30]]
---
Quy trình chuẩn hóa và tái lập Sổ Nhật ký chung từ dữ liệu kế toán thô do doanh nghiệp cung cấp theo biểu mẫu S03a-DN (Thông tư 200/2014/TT-BTC hoặc Thông tư 99/2025/TT-BTC) [[conversations/2026-11-30]]:
1. Cấu trúc mỗi bút toán gồm tối thiểu hai dòng riêng biệt (dòng ghi Nợ và dòng ghi Có), phản ánh tài khoản đối ứng, số chứng từ, ngày tháng và số tiền phát sinh [[conversations/2026-11-30]].
2. Bổ sung trường số dòng dữ liệu gốc để truy vết đối chiếu ngược lại file gốc của doanh nghiệp [[conversations/2026-11-30]].
3. Kiểm tra tính toàn vẹn và cân đối qua các bước [[conversations/2026-11-30]]:
   - Kiểm tra cân đối Nợ/Có theo từng chứng từ: phát hiện các trường hợp bút toán đối ứng lệch số chứng từ (ví dụ: dòng Nợ 152 phiếu nhập kho, dòng Có 1111 phiếu chi) (thực tế tính đến 2026-11-30) [[conversations/2026-11-30]].
   - Khớp phát sinh theo từng tài khoản cấp 1 và tài khoản chi tiết giữa Nhật ký chung với Bảng cân đối số phát sinh tài khoản cùng niên độ kế toán [[conversations/2026-11-30]].
   - Khớp phát sinh lũy kế giữa Nhật ký chung và Sổ cái (mẫu S03b-DN); lưu ý xử lý việc doanh nghiệp hạch toán tài khoản tổng hợp cấp 1 (TK 111) so với tài khoản chi tiết (TK 1111) [[conversations/2026-11-30]].
