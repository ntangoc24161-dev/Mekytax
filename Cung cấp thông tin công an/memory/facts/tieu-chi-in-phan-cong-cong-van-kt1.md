---
type: preference
provenance: user
origin: javis-learned
created: 2026-11-05
updated: 2026-12-08
source: chat 2026-12-08 (027f9826)
---
Yêu cầu nghiệp vụ in phân công công văn Tổ KT1 (chốt 08/12/2026):
- Đối tượng: Chỉ in các công văn có phân công Tổ KT = `KT1` và tình trạng = `Mới`.
- Nguồn chia: cột cán bộ xử lý ghi chung nhóm (`Nhóm 1` … `Nhóm 4`), không tra DB NNT/`KTR1`.
- Bản in cho nhóm: bản sao công văn gốc, đóng `NHÓM n (tên ngắn thành viên)`, MST/tên công ty KT1, ngày giao cần cung cấp lên mép trên trang 1. Không đóng họ tên đầy đủ. Không ghi đè file gốc trong thư mục CV.
- Phiếu nội bộ tờ riêng: theo nhóm và từng công văn; ngày giao; các MST; tên công ty. Có thể ghi thành viên nhóm trên phiếu này, không chia từng người.
- Cơ chế: in đồng loạt khi có lệnh; xem trước Telegram bot CA rồi mới chốt.
