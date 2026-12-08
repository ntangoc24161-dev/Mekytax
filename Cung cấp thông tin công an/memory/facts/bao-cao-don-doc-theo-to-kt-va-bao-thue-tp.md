---
type: preference
provenance: user
origin: javis-learned
created: 2026-12-07
updated: 2026-12-07
---
- Người dùng yêu cầu bảng Excel danh sách việc cần đôn đốc và báo Thuế TP, tách theo Tổ KT1, KT2, KT3.
- Cấu trúc đã dùng: sheet TONG_HOP, DON_DOC_KT1, DON_DOC_KT2, DON_DOC_KT3, DON_DOC_TAT_CA, BAO_THUE_TP, HUONG_DAN.
- Mỗi dòng đôn đốc có số CV, MST, tên DN, cán bộ, trạng thái, hạn, quá hạn, việc cần làm.
- File lưu ở `exports/` của brain và một bản cạnh file tháng 11 trên Drive, tên dạng `don-doc-bao-thue-tp-tcs3-<ngày>.xlsx`.
- Việc báo Thuế TP gồm: CV sổ đã xong nhưng Thuế TP còn ghi thiếu TCS3, CV ghi sai số, và CV lớn mà phần TCS3 vẫn mở.
- Việc soạn văn bản gửi Thuế TP chỉ làm khi người dùng yêu cầu.
