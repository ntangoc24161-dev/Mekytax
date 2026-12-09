---
type: reference
provenance: source
origin: javis-learned
created: 2026-12-08
updated: 2026-12-08
---
Ngày 08/12/2026 người dùng hỏi các file sinh ra ở Lệnh 3. Theo playbook và skill `phan-tich-ho-so-thue`, bộ lõi gồm 3 file:

1. `KQ3_Ket_luan_danh_gia_<MST>_<KY>_v<n>.xlsx`: 2 sheet `KQ3` và `Danh_gia_28_tieu_chi_rui_ro`.
2. `KQ3_Danh_gia_Dau_hieu_Bat_thuong_<MST>_<KY>.xlsx`.
3. `KQ3_NNT_Giai_trinh_Chi_tiet_<MST>_<KY>.xlsx`: 10 sheet (00 đến 9); có đánh giá mặt hàng thì thêm sheet `10_Mat_hang_mua_ban`. Sheet thiếu nguồn ghi `KHÔNG_ĐỦ_DỮ_LIỆU`.

Bản gửi công ty là tệp riêng, không chứa F0/F1, mức rủi ro, mã quy tắc; tệp giải trình chỉ dùng nội bộ (theo câu trả lời của Javis trong phiên).

**Còn lệch (kiểm ngày 08/12/2026):** `skills/giai-doan-3-hoan-chinh-ho-so/SKILL.md` quanh dòng 103 vẫn mô tả `KQ3_<MST>_<KY>_v<n>.xlsx` 9 sheet. Javis đã đề nghị viết lại, chưa thấy người dùng chốt.

**Áp dụng:** khi nói về đầu ra Lệnh 3, theo bộ 3 file trên, không lấy hợp đồng 9 sheet. Xem [[decision-chot-kq3-2-sheet-va-gop-6-chuyen-vien]].
