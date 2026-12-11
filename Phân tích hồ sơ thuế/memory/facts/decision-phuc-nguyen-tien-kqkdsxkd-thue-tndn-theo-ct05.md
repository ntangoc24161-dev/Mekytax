---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-09
updated: 2026-12-09
source: chat 2026-12-09 (337682f9)
---
- Dòng 27 = tổng thuế TNDN cả năm của tờ khai (ctG hoặc C16 cột ct05). Không lấy ô chênh lệch so với tờ khai ban đầu (ct06 hoặc ô ct3 của PL01_KHBS), vì sẽ ra số sai (2020: 10.626.970 thay vì 41.972.077).
- Giá trị đã chốt: 2020 = 41.972.077 (tờ khai bổ sung); 2021 = 18.367.896 (L01); 2022 = 21.005.044 (L01); 2023 = 13.531.072; 2024 = 11.633.725 (lấy từ bảng chi tiết L01; L02 không có bảng này); 2025 = 27.835.203 (L01).
- Dòng 29 tính theo công thức dòng 26 trừ dòng 27.
- Quy tắc ánh xạ mới trong `mapping.yaml` (bản chính thức là `.claude\skills`): dòng 30 ← ctB1, dòng 31 ← ctB8, dòng chuyển lỗ ← ctC3, dòng thuế TNDN được miễn giảm ← ctC12. Không có dòng thu nhập được miễn giảm.
- Tên chỉ tiêu theo mẫu 03-1A của Thông tư 80 chưa ghi được vì máy không có mẫu; chờ user gửi mẫu.

**Why:** 09/12/2026, user chốt 2021 theo L01, 2020 theo tờ khai bổ sung, 2024 theo L02 (sau đó Javis phát hiện L02 thiếu bảng thuế nên lấy số từ L01); bản `.claude\skills` do user xác nhận là chính thức.
**How to apply:** Khi bóc thuế TNDN từ XML, đọc cột tổng sau điều chỉnh và đối chiếu với ctG; sửa skill ở `.claude\skills` trước.
