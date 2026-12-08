---
type: decision
created: 2026-12-08
updated: 2026-12-08
source: chat 2026-12-08 (64c5f62f)
---
Ngày 08/12/2026 người dùng chốt ba việc: bật skill `soan-thao-van-ban`; dọn leftover conflict-remote và **chốt chuẩn vận hành KQ3 2 sheet**; gộp 6 chuyên viên lệnh lẻ vào 3 vai KQ.

**Chuẩn vận hành từ hôm nay:**
- Đầu ra GĐ3 là `KQ3_Ket_luan_danh_gia_<MST>_<KY>_v<n>.xlsx` gồm 2 sheet: `KQ3` (80 quy tắc) và `Danh_gia_28_tieu_chi_rui_ro` (28/28 tiêu chí, 7 cột).
- Master 8 sheet tách ngoài không dùng cho hồ sơ mới (K3 vòng 2). Hồ sơ Vạn Phát Thành / T&T Biên Hòa giữ như lịch sử.
- Lệnh lẻ ghi đúng sheet: GTGT/NCC/TNCN → KQ2.1; 511-632/kho/giá thành/công nợ → KQ2.2. Không xuất tệp chuyên đề `Tong_hop_*` / `Doi_chieu_511_632_*` làm sản phẩm giao.

**Gộp vai:**
- `chuyen-vien-gtgt-tndn` + `chuyen-vien-ncc-hoa-don` + `chuyen-vien-tncn` → `phan-tich-vien-cqt`
- `chuyen-vien-doanh-thu-gia-von` + `chuyen-vien-kho-gia-thanh` + `chuyen-vien-cong-no-tien-mat` → `phan-tich-vien-so-cty`
- KQ3 giữ `phan-tich-vien-so-sach-dn`

**Vì sao:** Playbook và một số fact cũ vẫn đòi Master 8 sheet, lệch với skill GĐ3 / trưởng phòng vòng 2. Sáu chuyên viên nằm ngoài workflow 3 giai đoạn nên lệnh lẻ dễ xuất file lệch mẫu.

**Áp dụng:** hồ sơ mới đi KQ1.1-KQ1.3 / KQ2.1 / KQ2.2 / KQ3 2 sheet. Không khôi phục 6 file chuyên viên. Cụm fact-index mem_70660486ea0b99ab763008cc / mem_8414a1e631d4e2e0534baa08 / mem_d1ab50a0825364fd3190129f vẫn xung đột ở tầng chỉ mục; chuẩn vận hành lấy quyết định này.
