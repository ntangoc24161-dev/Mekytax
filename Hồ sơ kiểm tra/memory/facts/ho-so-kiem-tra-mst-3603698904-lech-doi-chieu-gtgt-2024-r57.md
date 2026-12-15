---
type: business
provenance: assistant
origin: javis-learned
created: 2026-12-14
updated: 2026-12-14
source: chat 2026-12-14 (9b4b058b)
---
- **Thực tế tính đến 14/12/2026 (phân tích Bảng tính vụ 3603698904):** số **313.039.162** ở ô đối chiếu `R57` là thuế GTGT phải nộp năm 2024 theo số công ty đã khai, **không** phải tiền truy thu và **không** nằm trong tổng **20.149.347**.
- Cơ chế: số kiểm tra `D305` = **313.718.961**; `DTCHEP!C305` (số công ty khai) đang **trống (=0)**; trừ thuế GTGT truy thu 2024 `C57` = **679.799** → `R57` = **313.039.162**.
- Ô đúng cho số công ty khai: công thức `=GTGT!Q133` (cùng kiểu năm 2023 và 2025). Điền thì `R57` về 0; số truy thu giữ nguyên. Biên bản lấy từ `DTCHEP` sẽ trống cột số công ty khai năm 2024 nếu chưa sửa. (cần xác minh đã điền chưa trước khi in).
