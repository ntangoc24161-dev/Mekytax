---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-26
updated: 2026-12-26
---
Người dùng đã chốt đổi quy tắc chung: khi CV được phân cho KT1 và còn DN thuộc KT2/KT3, dòng ghi chú trên bản in KT1 ghi 'Tổng hợp chung' kèm tên công ty và MST từng DN KT2/KT3, thay cho '(không giao nhóm này)' và thay cho việc chỉ đếm số DN. Cột Nhóm vẫn chỉ ghi nhóm KT1. Đã áp dụng cho bản in v2 CV 11583 và đã sửa script in_phieu_nhom_kt1.py cùng skill in-phan-cong-kt1. (Nguồn: [[conversations/2026-12-26]])

**Vì sao:** Người dùng muốn biết cụ thể DN nào của tổ khác còn chung công văn, không chỉ con số.

**Áp dụng:** Ghi tên và MST DN KT2/KT3 trong dòng 'Tổng hợp chung'. Script chỉ chạy trên Windows, nên chưa kiểm thử đầu cuối.
