---
type: wiki
status: active
tags: [wiki]
origin: javis-learned
created: 2026-12-23
updated: 2026-12-23
source: [[conversations/2026-12-23]]
---
Khi sheet tổng hợp (`DASHBOARD`) và cột phụ trên sheet nhập liệu (`NHAP_HO_SO`) dùng tham chiếu cố định theo dòng (ví dụ `$5:$946`, `$AE$982`) thay vì vùng tự giãn, mọi dòng dữ liệu mới nằm ngoài mốc bị bỏ sót khỏi KPI theo tháng/trạng thái (thực tế tính đến 23/12/2026) [[conversations/2026-12-23]].

Cột phụ suy trạng thái gộp theo số công văn (ví dụ cột `AO` đếm bằng `COUNTIFS`/`COUNTIF` trong phạm vi khóa) có thể cho cả hai vế bằng 0 khi dòng nằm ngoài vùng đếm, dẫn tới gán nhầm trạng thái tổng hợp (ví dụ nhảy thành `Tạm ngưng` dù cột trạng thái dòng vẫn khác) (thực tế tính đến 23/12/2026) [[conversations/2026-12-23]].

Định dạng ô kéo tràn tới cột cuối Excel làm file nặng bất thường và cần xóa vùng format thừa ngoài dải dùng (thực tế tính đến 23/12/2026) [[conversations/2026-12-23]].

Hướng xử lý bền: mở rộng hoặc bỏ khóa cứng phạm vi ngay khi phát hiện lệch KPI; chuyển vùng dữ liệu sang Excel Table (`ListObject`) để cột tính toán tự tràn theo dòng mới (mục tiêu) [[conversations/2026-12-23]].
