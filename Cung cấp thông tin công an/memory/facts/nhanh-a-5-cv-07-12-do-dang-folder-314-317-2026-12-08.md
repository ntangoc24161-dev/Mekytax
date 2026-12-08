---
type: business
provenance: source
origin: javis-learned
created: 2026-12-08
updated: 2026-12-08
---
Việc nền chạy tiếp B1 nhánh A cho 5 CV Công an ngày 07/12/2026 (13047, 2552, C46028, 677, 1124) bị chặn: B1 chưa qua kiểm chứng sau 3 lượt, câu trả lời chỉ có 2 dòng `JAVIS_LESSON`, quy trình không chạy các bước sau.

**Thực tế tính đến khoảng 12:37 ngày 08/12/2026 (theo bước kiểm chứng):**
- Đã có folder **314-317** chứa 8 PDF. Vì vậy STT lớn nhất 313 ghi trong yêu cầu đã cũ.
- File khoá `~$Bao_cao_cong_van.xlsx` còn tồn tại.
- Tìm 13047, 2552, C46028, 1124 trên `NHAP_HO_SO` không thấy; 40 dòng chưa được ghi.
- Chưa rõ trạng thái dòng của CV 677, ánh xạ CV với từng folder và việc MOVE khỏi CV MOI (cần xác minh).

**Đầu vào có sẵn:** `ho-so-cv-moi-2026-12/md/B1-boc-tach-2026-12-07.md` và `B1-so-rows-2026-12-07.json` (40 dòng).

**Áp dụng:** Khi chạy tiếp, đọc lại sổ sống và danh sách folder trước, dùng lại folder 314-317 đã có để tránh tạo trùng, không bóc tách lại từ đầu. Vẫn cần đối chiếu MST 3603983394 (đang gắn cho 2 tên doanh nghiệp) và ngày của CV C46028 với bản gốc.
