---
superseded_by: lenh-gui-zalo-cv45-chua-gui-vi-mat-phien-2026-12-17
type: business
provenance: assistant
origin: javis-learned
created: 2026-12-16
updated: 2026-12-16
---
**Thực tế tính đến ~15:17 16/12/2026:** Anh báo đã quét QR Zalo Agent. Trên máy chủ, file đăng nhập vẫn bản **18/11**, CLI `loggedIn: false`. Có ảnh QR mới lúc **14:55** nhưng chưa thành phiên. Có thể chưa bấm xác nhận trên điện thoại, hoặc QR hết hạn.

Thêm: kết nối MCP `javis` lỗi `Header 'X-Javis-Vault' has invalid value` nên phiên này không có `zalo_send_message`. Không gửi bằng CLI khi chưa đăng nhập.

Nháp KT2/KT3 vẫn sẵn `exports/gui-phan-cong-zalo/2026-12-16/`; hạn 3567 và 1902 để trống theo chốt sẵn.

**Áp dụng:** Sau khi trang Kết nối báo đã đăng nhập (và hub `javis` hết lỗi header), gửi ngay nháp đó, không hỏi lại. Cột O `Đang xử lý` chỉ sau khi gửi thành công. Liên quan: [[hen-8h-gui-zalo-kt23-16-12-preview-chua-gui-that]], [[preference-da-chot-gui-zalo-khong-hoi-lai]].


## Lịch sử
- [2026-12-17] Bị thay thế bởi [[lenh-gui-zalo-cv45-chua-gui-vi-mat-phien-2026-12-17]] (user đổi thông tin).
