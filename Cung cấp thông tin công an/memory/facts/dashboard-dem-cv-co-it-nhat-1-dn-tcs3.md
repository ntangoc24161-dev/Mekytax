---
type: decision
provenance: user
origin: javis-learned
created: 2026-12-01
updated: 2026-12-01
source: chat 2026-12-01 (d5f44ef4)
---
Ngày 01/12/2026 anh chốt lại: **công văn giữ 218**; **công ty đổi theo mốc mới = 482** dòng TCS3.

Trên `DASHBOARD` của `Bao_cao_cong_van.xlsx`:

- Cột mốc `BF` (trước 01/12) / `BG` (từ 01/12) theo năm-tháng `AP`/`AQ`, không dùng `DATE()` hay cột `AI`.
- A9 `TỔNG CÔNG VĂN` = `SUMIFS(AM, AT=1, BF=1) + SUMIFS(BD, BG=1)` → 218.
- G9 `TỔNG CÔNG TY TCS3` = `COUNTIFS(AT=1, BC=1, BF=1) + COUNTIFS(AT=1, BC=1, BG=1)` → 482 (đếm theo dòng).
- Bảng tháng cột Công văn giữ chốt 218; cột Công ty / thẻ trạng thái / pie lấy TCS3 (`BC`).
- `TỔ CHỨC TCS3` / `HKD TCS3` vẫn MST duy nhất (374 + 10).
- Cột ẩn `BD`/`BE`: công văn có ít nhất 1 DN TCS3, không xét dòng đầu nhóm.

Đối chiếu sổ 01/12/2026 18:07: A9 = **218**, G9 = **482**, B31 = 218, C31 = 482, tháng 12 = 0. Skill `theo-doi-cung-cap-ca` và `references/dashboard-kpi-tcs3.md` đã ghi quy tắc này.

**Vì sao:** 218 là số công văn đã dùng cả năm, không phải số công ty. Công ty theo mốc TCS3 là 482 dòng.

**Áp dụng:** không kéo G9 về 701 mọi CQT; không kéo A9 về `SUM(BD)` cho cả năm 2026.
