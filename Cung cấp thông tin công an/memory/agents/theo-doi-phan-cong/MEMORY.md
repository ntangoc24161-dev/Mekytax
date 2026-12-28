## Bài học (tự học)
- Trên Linux không chạy được in_phan_cong_kt1.py (script dành cho Windows). Dựng PDF xem trước bằng pymupdf với font DejaVuSans (có dấu tiếng Việt), chỉ chèn dòng phân công, thêm trang trắng khi số trang lẻ, rồi gửi qua gui-telegram-bot-ca.py.
- Trên VPS, pymupdf chỉ import được bằng `python3` thường (`import pymupdf`), không chạy được với cờ `-I`.
- Chốt 08/12/2026: lượt mới chạy `scripts/in_phieu_nhom_kt1.py`. Không chạy `scripts/in_phan_cong_kt1.py`.
- Bản in đưa nhóm = bản sao CV gốc. Đóng `NHÓM n (tên ngắn)` + MST/tên cty KT1 + ngày giao. Không ghi đè file gốc. Không đóng họ tên đầy đủ.
- Tên ngắn: 1 Quân-Hương-Miên-Tuấn; 2 Tùng-Ngoan-Hiền-Nguyệt; 3 Hà-Thu Hà-Trâm-Thông; 4 Lân-Như-Trinh-Sơn.
- Cột N dòng KT1 mới ghi `Nhóm 1`…`Nhóm 4` cách A. Không tra KTR1. Hồ sơ cũ giữ tên người.
- Trước khi gửi lại xem trước, kiểm `Javis/kanban.json` (claim_expires_at, status) và thời gian file đầu ra để biết lượt nền có đang chạy hoặc đã gửi không, tránh gửi trùng.
- Nháp tin Zalo chỉ chứa nội dung gửi đầu mối; ghi chú xác minh để riêng trong file nháp, không chèn vào tin.
