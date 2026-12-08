---
type: decision
provenance: user
origin: javis-learned
created: 2026-11-05
updated: 2026-12-08
source: chat 2026-12-08
---
**Quyết định (08/12/2026, chốt overlay 17:26):** Lệnh in phân công KT1 lấy công văn Tổ KT = KT1, trạng thái `Mới` trên sheet `NHAP_HO_SO`.

**Bản in cho nhóm cung cấp** = bản sao scan công văn gốc, đóng lên mép trên trang 1: tên nhóm kèm tên ngắn (`NHÓM 1 (Quân, Hương, Miên, Tuấn)`), MST + tên công ty KT1, ngày giao cần cung cấp. Không đóng họ tên đầy đủ. Không ghi đè file gốc trong thư mục CV.

**Phiếu bàn giao nội bộ** là tờ riêng: theo nhóm (`Nhóm 1` … `Nhóm 4`) và từng công văn (số CV, ngày giao, MST, tên công ty). Không in phiếu theo từng cán bộ, không dùng phiếu làm bản in đưa nhóm.

Thiếu nhóm trên cột N thì loại ra, báo lại, không tự gán bừa. Output `exports/in-phan-cong-kt1/` và Drive `IN PHAN CONG`. Script lượt mới: `scripts/in_phieu_nhom_kt1.py`. Script cũ `in_phan_cong_kt1.py` (dòng `CB: ...`) không dùng.

**Chốt trạng thái (18/11/2026, vẫn giữ):** Sau xem trước và người dùng **chốt in**, cột O = **`Đang xử lý`**.

**Vì sao:** Anh chốt cách A 08/12/2026: mỗi CV một nhóm, ghi chung. 17:26: ghi đè tên nhóm, công ty, ngày giao lên CV gốc khi in. 20:16: thêm tên ngắn thành viên trong ngoặc đơn sau tên nhóm.

**Áp dụng:** Skill `in-phan-cong-kt1`. Telegram bot CA `@Kiem_soat_dieu_phoi_bot` → chốt in → cột O.
