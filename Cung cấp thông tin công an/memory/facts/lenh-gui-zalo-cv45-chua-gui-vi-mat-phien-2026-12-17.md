---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-17
updated: 2026-12-17
---
~14:20 17/12/2026 anh lệnh **Gửi zalo** sau khi đã chốt chỉ CV hôm nay (CV 45/PC03-Đ2: KT2 Thiên Sơn Trang + Vinh Quang Phát tới CCT Nga - TT; KT3 HRS Đỗ Trần + PDF tới CCT Tiểu Điểm).

**Thực tế:** Zalo CLI `loggedIn: false`, file đăng nhập vẫn bản **18/11**; quét QR 16/12 chưa thành phiên. Hub `javis` lỗi header `X-Javis-Vault`, không có `zalo_send_message`. Chưa gửi thật, cột O 979-981 còn `Mới`.

**Vì sao:** Lệnh gửi đã chốt; kẹt kỹ thuật phiên Agent, không phải thiếu xác nhận.
**Áp dụng:** Khi trang Kết nối báo đã đăng nhập, gửi ngay nháp `exports/gui-phan-cong-zalo/2026-12-17/` (bản sạch `00_NHAP_CV45_ban-sach.txt`), **không hỏi lại**, **không gửi 10 CV đợt 16/12**. Cột O `Đang xử lý` chỉ sau khi gửi thành công. Thay thế phần áp dụng cũ của [[quet-qr-zalo-chua-luu-phien-chieu-16-12]].
