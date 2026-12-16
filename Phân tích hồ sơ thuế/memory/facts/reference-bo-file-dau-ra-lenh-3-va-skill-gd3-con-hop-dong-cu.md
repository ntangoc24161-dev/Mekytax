---
type: reference
provenance: source
origin: javis-learned
created: 2026-12-08
updated: 2026-12-15
source: chat 2026-12-15 (e357b727)
---
Ngày 08/12/2026 người dùng hỏi các file sinh ra ở Lệnh 3. Bộ KQ3 nội bộ gồm 3 file:

1. `KQ3_Ket_luan_danh_gia_<MST>_<KY>_v<n>.xlsx`: 2 sheet `KQ3` và `Danh_gia_28_tieu_chi_rui_ro`.
2. `KQ3_Danh_gia_Dau_hieu_Bat_thuong_<MST>_<KY>.xlsx`.
3. `KQ3_NNT_Giai_trinh_Chi_tiet_<MST>_<KY>.xlsx`: 10 sheet (00 đến 9); có đánh giá mặt hàng thì thêm sheet `10_Mat_hang_mua_ban`. Sheet thiếu nguồn ghi `KHÔNG_ĐỦ_DỮ_LIỆU`. Chỉ dùng nội bộ.

**Chốt 15/12/2026:** chat "chạy lệnh 3" còn lập bản gửi `KQ3_Gui_NNT_Giai_trinh_<MST>_<KY>.xlsx` (gửi công ty) bằng `bo_dung/chay.py`. Xem [[decision-lenh-3-kem-ban-gui-nnt]].

Bản gửi không chứa F0/F1, mức rủi ro, mã quy tắc.

**Còn lệch:** `skills/giai-doan-3-hoan-chinh-ho-so/SKILL.md` mục "Hợp đồng đầu ra" vẫn mô tả KQ3 9 sheet cũ. Không lấy hợp đồng 9 sheet. Xem [[decision-chot-kq3-2-sheet-va-gop-6-chuyen-vien]].
