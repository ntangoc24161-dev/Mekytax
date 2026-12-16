---
type: wiki
title: Playbook lệnh theo bước - Phân tích hồ sơ thuế
updated: 2026-12-15
---

# Playbook lệnh theo bước (công ty mới)

Catalog mọi skill (kèm skill cạnh QLRR / mở hồ sơ / bên mua CVCBRR): `playbook-tat-ca-skill.md`.

Mục tiêu: làm **từng module riêng** khi chưa đủ hồ sơ, không chờ đủ 100% dữ liệu rồi mới chạy. Mỗi bước có đầu vào tối thiểu, câu lệnh copy-paste, file ra, và điều kiện bỏ qua.

Thay placeholder:
- `<FOLDER>` = đường dẫn tuyệt đối thư mục DN (`...\<TEN>_<MST>`)
- `<MST>`, `<TEN>`, `<KY>` = mã số thuế, tên ngắn, niên độ (vd `2022-2025`)

Chuẩn KQ cuối: **KQ3 2 sheet** (`KQ3` 80 quy tắc + `Danh_gia_28_tieu_chi_rui_ro` đủ 28/28 tiêu chí 7 cột), font Times New Roman. Master 8 sheet tách ngoài không dùng cho hồ sơ mới (K3 vòng 2, chốt 08/12/2026). Không dùng bản rút gọn.
Kỹ thuật Excel CD1 (MST, HĐ trùng, cụm cùng ngày, BKMV-NKC 133): skill `lam-sach-cd1-mst-hoa-don` và `skills/phan-tich-ho-so-thue/references/excel-cd1-hv-bt5-bt9.md`.

## Thứ tự tối ưu (đường nhanh) và Ánh xạ 3 giai đoạn

Quy trình module hóa được ánh xạ vào **3 giai đoạn** (chi tiết xem `playbook-3-giai-doan.md`):

- **Giai đoạn 1 (Kiểm kê & Đánh giá mức A–E):** Bước 0. Skill chủ: `giai-doan-1-kiem-ke-danh-gia`. Xuất `KQ1_<MST>_<KY>_v1.xlsx`.
- **Giai đoạn 2 (Dữ liệu CQT, 57 quy tắc khi chưa có sổ DN):** Bước 0b, 1, 1b, 2, 3, 4, 4b. Skill chủ: `giai-doan-2-phan-tich-du-lieu-co-quan-thue`. Vai `phan-tich-vien-cqt`. Xuất `KQ2.1_Phan_tich_CQT_<MST>_<KY>_v<n>.xlsx`.
- **Giai đoạn 3 (Hoàn chỉnh hồ sơ & Sổ sách DN, 23 quy tắc):** Bước 5, 6, 7, 8, 9, 10. Skill chủ: `giai-doan-3-hoan-chinh-ho-so`. Bước 5-8 do vai `phan-tich-vien-so-cty` ghi vào KQ2.2; Bước 9-10 do vai `phan-tich-vien-so-sach-dn`. Xuất `KQ3_Ket_luan_danh_gia_<MST>_<KY>_v<n>.xlsx` (2 sheet).

```
0 Kiểm kê (GĐ1) → 0b Tổng hợp đầu vào (HĐĐT + Bảng kê + NLĐ)
→ 1 Bảng kê (nếu chưa gộp) → 1b Làm sạch MST/HĐ trùng → 2 GTGT/TNDN/HĐĐT → 3 NCC rủi ro
→ 4 TNCN → 4b loại lương chủ DNTN/TNHH MTV (Hết GĐ2) → 5 511-632 → 6 XNT → 7 Giá vốn/Giá thành
→ 8 Công nợ/Tiền mặt (cụm cùng ngày) → 9 KQ3 2 sheet (80 QT + 28 TC) → 10 Đề cương (Hết GĐ3)
```

Làm song song được khi đã có dữ liệu: **(2)+(3)+(4)**; **4b sau 4**; **(5)+(6)+(8)**.

---

## Bước 0 - Kiểm kê & checklist (luôn làm trước)

**Skill:** `to-chuc-ho-so-kiem-tra-thue` (dựng folder 4 bước, phân loại file, 1 checklist A4, xóa nguồn cũ). Playbook này không lặp lại cây thư mục.

**Cần:** đường dẫn tuyệt đối; nếu folder chưa chuẩn thì skill kia tạo `<TEN>_<MST>` trước.

**Lệnh:**
```
Tổ chức / kiểm kê hồ sơ tại <FOLDER>
MST <MST>, kỳ <KY> theo skill to-chuc-ho-so-kiem-tra-thue.
Xuất 1 checklist A4 tại 4. KET QUA PHAN TICH/CHECKLIST_TONG_HOP_HO_SO.xlsx.
Nêu module phân tích nào chạy được ngay.
```

**Ra:** folder chuẩn + checklist + danh sách module sẵn sàng.
**Thiếu gì thì dừng:** chưa có folder tuyệt đối / chưa biết MST-kỳ.

---

## Bước 0b - Tổng hợp dữ liệu đầu vào (HĐĐT + Bảng kê + NLĐ)

**Skill:** `tong-hop-dau-vao-hddt-bang-ke-nld` (gộp 3 nguồn độc lập, mẫu 02; không trộn HĐĐT với bảng kê trên 1 sheet chi tiết).

**Cần tối thiểu:** folder `1.2` (HĐĐT) và/hoặc `2.5` (bảng kê); XML/phụ lục TNCN nếu có NLĐ.

**Lệnh:**
```
Tổng hợp dữ liệu đầu vào trước phân tích cho <FOLDER>
MST <MST> kỳ <KY> theo mẫu 02_Tong_hop_dau_vao_HDDT_BangKe_NLD_MAU.xlsx:
1) HĐĐT CQ thuế → 2 sheet HDDT_Mua_vao, HDDT_Ban_ra (lọc HĐ hủy/thay thế).
2) Bảng kê công ty → 2 sheet Bang_ke_Mua_vao, Bang_ke_Ban_ra (bỏ dòng Tổng cộng).
3) NLĐ qua các năm → 1 sheet Tong_hop_NLD; ghi nguồn 05-1 hoặc 05-2.
   Nếu nguồn 05-2 mà công ty không trích 10% → Đề xuất kiểm tra cam kết = Có.
4) Điền Tom_tat_kiem_tra (Đủ/Thiếu/Mỏng).
Lưu Tong_hop_dau_vao_HDDT_BangKe_NLD_<MST>_<KY>.xlsx vào cau-thanh.
Không trộn HĐĐT với Bảng kê chung một sheet chi tiết.
```

**Ra:** 1 file 7 sheet (Huong_dan, Tom_tat, 4 sheet HĐ/BK, Tong_hop_NLD).
**Thiếu một nguồn:** vẫn xuất các sheet có dữ liệu; đánh Thiếu/Mỏng trên Tom_tat, không để số 0 giả.

---

## Bước 1 - Gộp bảng kê mua vào / bán ra

**Skill:** `tong-hop-dau-vao-hddt-bang-ke-nld` (phần bảng kê 2 sheet; lọc Tổng cộng).

**Cần tối thiểu:** file bảng kê quý/tháng trong `1.2` hoặc `2.5`.

**Lệnh:**
```
Tổng hợp bảng kê mua vào bán ra của <FOLDER>
lưu tại 2. HO SO NNT CUNG CAP\2.5. Bang ke mua vao ban ra\
thành Bang_ke_mua_vao_ban_ra_tong_hop_<KY>.xlsx
2 sheet: mua vao, ban ra.
Lọc bỏ dòng Tổng cộng, giữ đối tác tên TỔNG CÔNG TY.
Map cột theo header, khử trùng kỳ bổ sung (lấy bản BS mới nhất).
Sao lưu thêm vào 4. KET QUA PHAN TICH\cau-thanh\
```

**Ra:** file 2 sheet + tổng HĐ/doanh số/thuế theo năm.
**Chưa có bảng kê:** bỏ qua; dùng tạm `HDDT.xlsx` nhưng ghi rõ độ phủ mỏng.

---

## Bước 1b - Làm sạch MST & đối chiếu HĐ (CD1 BT5-BT9, không tách mẫu 03)

**Skill:** `lam-sach-cd1-mst-hoa-don`. Công thức đầy đủ: `skills/lam-sach-cd1-mst-hoa-don/references/excel-cd1-hv-bt5-bt9.md`.

**Cần:** bảng kê hoặc HĐĐT đã gộp; tốt hơn có NKC/sổ cái để BT8/BT9.

**Chốt 2026-10-11:** không xuất riêng file `03_Lam_sach_CD1_BT5_BT9` làm kết quả DN. Gắn kỹ thuật vào bảng biểu nghiệp vụ:
- **BT6** → cột `MST_chuan` trên bảng kê mua vào/bán ra (và mọi hồ sơ có MST công ty gửi).
- **BT5** → đối chiếu HĐĐT CQ thuế ↔ bảng kê NNT theo D08: cột trạng thái `KHOP` / `CHI_CO_BANG_KE` / `CHI_CO_HDDT`, cột "Giá trị không có trên bảng kê", cột tình trạng HĐĐT, thống kê không khớp.
- **BT7** → cụm cùng ngày cùng MST vượt ngưỡng, gắn sheet `Cong_no_va_Ngan_hang` (sao kê NH nếu có).
- **BT8/BT9** → thuế GTGT mua vào theo tháng/năm: bảng kê ↔ HĐĐT (loại HĐ hủy/thay thế) ↔ PS Nợ TK `133*`; gắn `Tong_hop_GTGT_TNDN` Phần III.

**Lệnh:**
```
Chạy CD1 BT5-BT9 tại <FOLDER> kỳ <KY> và gắn vào bảng biểu (không tạo mẫu 03 tách):
1) BT6 chuẩn hóa MST trên bảng kê + HĐĐT.
2) BT5 đối chiếu HĐĐT ↔ bảng kê theo quý (D08): cột trạng thái KHOP / CHI_CO_BANG_KE / CHI_CO_HDDT; cột "Giá trị không có trên bảng kê" ghi 0 nếu KHOP, ghi tiền chưa thuế nếu CHI_CO_HDDT; giữ cột tình trạng HĐĐT, không ẩn dòng; hóa đơn đã thay thế (mã 4), đã hủy (mã 6) không cộng vào số cần giải trình, ghi riêng số lượng và tiền; bán ra so tờ khai [34]/[35], mua vào so [23]/[24] cùng quý và ghi chênh lệch.
3) BT7 cụm cùng ngày cùng NCC (ngưỡng 20tr đến 06/2025; 5tr từ 07/2025).
4) BT8/BT9 thuế theo tháng BKMV vs HĐĐT vs Nợ 133 NKC; khóa SoHD|MST / SoHD.
Lưu Doi_chieu_BT5_BT9_<MST>_<KY>.xlsx vào cau-thanh; nhúng tóm tắt vào Master.
Tham chiếu references/excel-cd1-hv-bt5-bt9.md.
```

**Ra:** file chuyên đề trong `cau-thanh/` + cột/phụ lục trên Master; không cần file 03 riêng.
**Bỏ qua khi:** đã chuẩn hóa/đối chiếu trong pipeline trước đó và ghi rõ trong báo cáo.

---

## Bước 2 - Đối chiếu GTGT / TNDN / HĐĐT (CBRR)

**Skill:** `doi-chieu-gtgt-tndn-cbrr` (2 sheet chuẩn CBRR). CD1 BT8/BT9 mua vào vs 133: `lam-sach-cd1-mst-hoa-don`.

**Cần:** XML GTGT + TNDN (+ Bảng kê hoặc HĐĐT).

**Lệnh:**
```
Đối chiếu tờ khai GTGT - QTT TNDN - bảng kê - HĐĐT chuẩn CBRR
cho <TEN> MST <MST> tại <FOLDER>
kỳ <KY>.
Ghi vào KQ2.1 sheet `KQ2_Doi_chieu_GTGT` (Bảng 1.1 theo mẫu GTGT.XLSX, kỳ thực tế).
Bóc tách kỳ BS, HĐ hủy/thay thế, nguyên nhân lệch. Không kết luận gian lận khi còn lệch chưa bóc hủy/BS.
Map năm BCTC theo doanh thu nếu kyKKhai lệch, gắn độ tin cậy.
Nếu có HĐĐT mua + BKMV + NKC: đối chiếu thêm khóa SoHD|MST và thuế BKMV vs PS Nợ 133* theo tháng (CD1 BT8/BT9).
Không xuất Tong_hop_doi_chieu_GTGT_TNDN_* làm sản phẩm giao.
```

**Ra:** số liệu trên sheet `KQ2_Doi_chieu_GTGT` của KQ2.1.
**Thiếu XML quý:** vẫn chạy các năm có; liệt kê quý thiếu, không bịa số.

---

## Bước 3 - Đối chiếu NCC rủi ro (NCC: sheet F0 và danh bạ; NNT: F0, F1, CA)

**Skill:** `doi-chieu-ncc-mua-vao-rui-ro`.

**Cần:** bảng kê mua vào (hoặc HĐĐT mua) + sổ CVCBRR + (tuỳ chọn) Công an + danh bạ.

**Lệnh:**
```
Đối chiếu NCC mua vào với CVCBRR và danh bạ cho <FOLDER>
Phần 1: NNT <MST> với sheet F1 và Bao_cao_cong_van.xlsx, ghi số CV + nguồn trích.
Phần 2: người bán sheet mua vao với sheet F0.
Ghi vào KQ2.1 sheet `KQ2_NCC_mua_vao` đủ 100% hóa đơn hợp lệ:
- Phần 1 NNT vs F0/F1/CA; Phần 2 người bán CHỈ sheet F0 (N03); HD04 Top-5 gộp MST
- Cột nguồn Bảng kê/HĐĐT/Chung, cờ F0, ĐKKD, công văn
Không rút gọn chỉ lấy NCC bất thường. Không xuất Tong_hop_NCC_mua_vao_CV_trang_thai.xlsx làm sản phẩm giao.
```

**Ra:** số liệu trên sheet `KQ2_NCC_mua_vao` của KQ2.1.
**Thiếu danh bạ:** vẫn đối NCC với sheet F0; ghi thiếu trạng thái ĐKKD.

---

## Bước 4 - TNCN & (nếu có) đa nguồn

**Skill:** `tong-hop-tncn-da-nguon`. Chính sách TNCN: skill chung `thue-tncn`.

**Cần:** XML QTT TNCN; tốt hơn có tờ khai quý + bảng lương + file tra cứu đa nguồn.

**Lệnh:**
```
Tổng hợp QTT TNCN và danh sách NLĐ MST <MST> kỳ <KY>
từ XML tại <FOLDER>\1. DU LIEU THO NGANH THUE\1.1. To khai XML
ghi vào KQ2.1 sheet `KQ2_TNCN_LD2`. Tách 05-1 / 05-2.
05-2 không trích 10%: đánh dấu đề xuất kiểm tra cam kết.
Nếu có file tra cứu đa nguồn ở 3.3 thì đối chiếu TC22/TC23, trùng CCCD.
Đối chiếu tổng TNCT theo năm với QTT (Phần I) trước khi ghi. Sheet nguồn `2. Danh sach NLĐ (05-1BK)`: tiêu đề dòng 4, dữ liệu từ dòng 5; đọc theo tên cột (bản đã gặp: MST cá nhân cột D, Tổng TNCT cột H, Giảm trừ BHBB cột L, Thuế đã khấu trừ cột P).
Không xuất Tong_hop_TNCN_va_Da_nguon_* làm sản phẩm giao.
```

**Ra:** số liệu trên sheet `KQ2_TNCN_LD2` của KQ2.1.

**Kiểm bắt buộc trước khi ghi KQ2.1 (Phần I và III):**
- Tổng TNCT từng năm của danh sách NLĐ phải bằng TNCT theo QTT ở Phần I, và số dòng từng năm bằng số lao động. Lệch thì dừng, tìm dòng thiếu MST hoặc dòng trùng trước khi ghi.
- Đếm người theo định danh đã ghép, không theo số dòng hay số MST khác nhau.

**Quy tắc định danh NLĐ (mọi phép gộp đều ghi cờ để cán bộ xác nhận):**
- Số 12 chữ số ở cột MST là số định danh cá nhân, được dùng làm MST từ 01/7/2025 (Thông tư 86/2024/TT-BTC); tờ khai bổ sung nộp sau mốc này cho năm cũ cũng có thể ghi như vậy. **Giữ nguyên ở cột MST**, đồng thời ghi vào cột CCCD. Không xóa MST, không coi là lỗi.
- Cùng một người có thể mang MST 10 số ở năm cũ và số định danh 12 số ở năm mới. Phải ghép hai mã thành một dòng, nếu không sẽ đếm trùng người: ghép theo CCCD (Phần II hoặc tra cứu đa nguồn); không có CCCD thì ghép theo họ tên khi chỉ có đúng một MST 10 số trùng tên.
- Dòng trống MST, cùng họ tên với một MST duy nhất ở năm khác: gộp theo tên.
- Trùng tên mà có từ hai mã trở lên, hoặc không ghép được: để riêng, ghi "cần xác định".
- Nguồn thường không có CCCD. Cột "đa nguồn" và "trùng CCCD" chỉ kiểm được khi có CCCD; dòng thiếu ghi rõ "chưa kiểm được", không ghi "Không".
- Trùng CCCD chỉ xét trong cùng một năm (N13). Cùng CCCD ở hai năm với hai MST khác nhau là ghép một người.
- CCCD trùng nhưng khác họ tên qua các năm: ghi là **rủi ro cần giải trình** (N12), kèm cặp CCCD, họ tên và MST từng năm. Không kết luận sai phạm khi chưa có CCCD gốc.

**Ánh xạ và nguồn (N14, N15):**
- ct19 (thuế đã khấu trừ) và ct22 (thu nhập tính thuế) theo tên thẻ XML là chưa kiểm chứng. Đánh dấu rõ cho đến khi đối chiếu với nhãn mẫu tờ khai chính thức. Số 0 ở ct19 không tự coi là lỗi ánh xạ; ghi là dữ liệu cần giải trình nếu cùng thu nhập nhưng khấu trừ khác nhau.
- Khi có cả bản bổ sung và bản chính thức cùng kỳ, dùng bản bổ sung và ghi ở dòng QTT số người, tổng TNCT chênh so với bản chính thức.
- Lương 05-1 hạch toán vào TK 622 hay 6421 cần bảng lương để tách. Khi chưa có, ghi "chưa tách được" và không gán cho chi phí QLDN hay giá vốn.

**Sửa sheet có công thức:** khối Phần III của mẫu chỉ có 25 dòng, số người thật thường nhiều hơn. Không dùng chèn dòng tự động của thư viện (openpyxl không cập nhật tham chiếu). Khi mở rộng, dịch toàn bộ tham chiếu tới các dòng nằm sau khối (cùng sheet và sheet khác trỏ vào, ví dụ `KQ2_Tong_hop_co`), cập nhật merge, chiều cao dòng, định dạng có điều kiện. Sao lưu tệp gốc trước; mỗi lần chạy lại dựng từ bản sao lưu.

**Thiếu đa nguồn:** vẫn lập QTT; đánh dấu TC22/TC23 chờ bổ sung.

---

## Bước 4b - Loại lương chủ DNTN / chủ TNHH MTV kiêm GĐ

**Skill:** `loai-luong-chu-dntn-tnhh-mtv`. Playbook: `skills/loai-luong-chu-dntn-tnhh-mtv/playbook-lenh.md`.

**Cần:** loại hình DNTN hoặc TNHH MTV do cá nhân làm chủ; XML 05-1. Tốt hơn có TMS `DIRNA`/`NAME_FIRS` và bảng lương `2.4`.

**Lệnh:**
```
Xét loại chi phí lương chủ DNTN / chủ TNHH MTV kiêm GĐ
cho <TEN> MST <MST> tại <FOLDER> kỳ <KY>
theo skill loai-luong-chu-dntn-tnhh-mtv.
Ghép TMS chủ/GĐ với 05-1 từng năm. Chỉ loại A1/B1.
Ghi KQ2.1!KQ2_TNCN_LD2. Chưa trừ 642 Số kiểm tra trên Bang tinh.
```

**Ra:** khối loại lương trên `KQ2_TNCN_LD2`.
**Không đúng loại hình:** `KHÔNG_ÁP_DỤNG`, bỏ qua.
**Thiếu 05-1:** `KHÔNG_ĐỦ_DỮ_LIỆU`.

---

## Bước 5 - Đối chiếu 511-632 (DN thương mại / có sổ)

**Skill:** `doi-chieu-511-632`.

**Cần:** sổ chi tiết 511 (PS Có), 632 (PS Nợ); tốt hơn có bảng kê bán ra để chuẩn tên hàng.

**Lệnh:**
```
Đối chiếu tự động doanh thu - giá vốn theo skill doi-chieu-511-632
cho công ty <TEN> MST <MST> tại <FOLDER> kỳ <KY>.
Dùng tool `skills/doi-chieu-511-632/assets/Tool_DC_511_632.xlsm`.
Ghi tổng hợp theo năm + cột Đánh giá tuân thủ vào KQ2.2 sheet `KQ2_511_632`;
chi tiết HĐ/ngày CT/mặt hàng, cờ bán dưới giá vào `KQ2_511_632_Chi_tiet`.
Khóa ghép lấy từ skill, không bịa khóa.
Không xuất Doi_chieu_511_632_* làm sản phẩm giao.
```

**Ra:** số liệu trên sheet `KQ2_511_632` và `KQ2_511_632_Chi_tiet` của KQ2.2.
**Chưa có sổ 511/632:** treo bước này; vẫn làm Bước 2 từ tờ khai.

---

## Bước 6 - XNT & Kho (TC3)

**Skill:** `phan-tich-xnt-kho`.

**Cần:** sổ XNT 152/155 (SX) hoặc 156 (thương mại) + BCTC.

**Lệnh:**
```
Phân tích XNT kho tại <FOLDER> kỳ <KY>.
DN thương mại: TK 156. DN sản xuất: 152+155 (+156 nếu có).
Đối chiếu tồn CK với BCTC: B01-DN dùng [141] = 152+155+156; B01-DNN dùng ct140. ct141 = 0 trên mẫu DNN không có nghĩa HTK = 0.
Đối chiếu xuất kho với GV 632.
Ghi vào KQ2.2 sheet `KQ2_Kho_Gia_thanh`, không để giá trị 0 nếu đã có sổ.
```

**Ra:** bảng XNT theo năm + tỷ lệ HTK/DT.
**Bẫy:** đừng kết luận HTK=0 chỉ vì ct141=0 trên BCTC DNN.

---

## Bước 7 - Giá thành / cơ cấu chi phí (TC28)

**Skill:** `phan-tich-gia-thanh-dinh-muc`.

**Cần (SX):** sổ 154/621/622/627 + bảng giá thành + định mức.
**Cần (thương mại):** GV 632 + chi phí BH/QL từ TNDN/BCTC (+ kết quả 511-632).

**Lệnh SX:**
```
Phân tích giá thành và định mức tại <FOLDER> kỳ <KY>.
Bóc 621/622/627, khớp GV với BCTC [02] và TK 632.
Ghi vào KQ2.2 sheet `KQ2_Gia_thanh_va_Dinh_muc`.
```

**Lệnh thương mại:**
```
DN thương mại: lập KQ2.2 sheet `KQ2_Gia_thanh_va_Dinh_muc` theo cơ cấu
Doanh thu - GV 632 - lãi gộp - chi phí bán hàng/QLDN (từ TNDN),
không bắt buộc 621/622/627.
```

---

## Bước 8 - Công nợ & tiền mặt / ngân hàng

**Skill:** `phan-tich-cong-no-tien-mat`. Cụm cùng ngày CD1 BT7: `lam-sach-cd1-mst-hoa-don`.

**Cần:** sổ 131/331/111/112; sao kê NH (Excel tốt hơn PDF).

**Lệnh:**
```
Phân tích công nợ 131/331 và quét chi tiền mặt TK 111 tại <FOLDER> kỳ <KY>.
Ngưỡng: >= 20 triệu đến 06/2025; >= 5 triệu từ 07/2025 (K5 đã chốt >=).
Quét cụm HĐ mua cùng ngày cùng NCC bằng SUMIFS (CD1 BT7A/BT7B); flag nhóm vượt ngưỡng.
Phân loại mục đích chi; nêu rõ sao kê đang PDF thì chưa kết luận thiếu UNC.
Ghi vào KQ2.2 sheet `KQ2_Cong_no_Tien_mat` bằng số liệu thật. PDF sao kê chưa OCR: `PDF - chưa kết luận`.
```

---

## Bước 9 - KQ3 2 sheet (80 quy tắc + 28 tiêu chí)

**Quyết định K3 (vòng 2, chốt 08/12/2026):** Master 8 sheet tách ngoài không dùng. Sheet `Danh_gia_28_tieu_chi_rui_ro` nằm trong KQ3. Đủ 28/28 tiêu chí, 7 cột chuẩn, không rút gọn.

**Cần:** đã có KQ1.3, KQ2.1, KQ2.2 (ô thiếu nguồn để trống, không điền 0).

**Lệnh:**
```
Lập KQ3 2 sheet cho <FOLDER> MST <MST> kỳ <KY>:
- Sheet KQ3: 80 quy tắc, 36 lấy số từ KQ2 (cột Z), 44 Trực tiếp
- Sheet Danh_gia_28_tieu_chi_rui_ro: 28/28 tiêu chí, 7 cột chuẩn, nhất quán với bảng 80 quy tắc
- Sheet nào thiếu dữ liệu: ghi rõ "Thiếu nguồn ..." hoặc KHÔNG_ĐỦ_DỮ_LIỆU, không để 0 giả
Không lập Master 8 sheet tách ngoài, không tách lại De_cuong / Chuoi_bang_chung kiểu cũ.
Map năm BCTC theo doanh thu nếu kyKKhai lệch.
```

**Ra:** `KQ3_Ket_luan_danh_gia_<MST>_<KY>_v<n>.xlsx` (2 sheet) + file dấu hiệu bất thường + file giải trình NNT 10 sheet (nội bộ) + `KQ3_Gui_NNT_Giai_trinh_<MST>_<KY>.xlsx` (gửi công ty). Chat "chạy lệnh 3" chạy luôn `bo_dung/chay.py` (thử rồi ghi) và `kiem_ban_gui.py`.

**Bắt buộc trên từng sheet KQ:** khối **đánh giá / nhận xét / kết luận / trọng tâm kiểm tra / hồ sơ cần giải trình** - không chỉ bảng số. Thiếu dữ liệu thì viết hiện trạng `thiếu/chưa đủ đầu vào`, không bỏ trống cả khối kết luận.

---

## Bước 10 - Đề cương / trọng tâm kiểm tra thực địa

**Cần:** Master đã có ít nhất các tiêu chí Cao/Trung bình.

**Lệnh:**
```
Từ KQ3 <TEN> MST <MST>, lập đề cương kiểm tra tại trụ sở:
liệt kê tiêu chí Cao/Trung bình trên sheet `Danh_gia_28_tieu_chi_rui_ro`,
mẫu chứng từ cần xem, NCC/HĐ trọng điểm, nội dung đã giải tỏa.
```

---

## Gói lệnh siêu ngắn (khi đã quen)

| Module | Skill | Câu siêu ngắn |
|---|---|---|
| Kiểm kê | `to-chuc-ho-so-kiem-tra-thue` | `Tổ chức / kiểm kê checklist <FOLDER>` |
| Đầu vào HĐĐT+BK+NLĐ | `tong-hop-dau-vao-hddt-bang-ke-nld` | `Tổng hợp đầu vào HĐĐT-Bảng kê-NLĐ <FOLDER>` |
| Bảng kê | `tong-hop-dau-vao-hddt-bang-ke-nld` | `Gộp bảng kê <FOLDER> vào 2.5` |
| Làm sạch khóa | `lam-sach-cd1-mst-hoa-don` | `Chuẩn hóa MST + quét HĐ trùng <FOLDER>` |
| GTGT-TNDN | `doi-chieu-gtgt-tndn-cbrr` | `Đối chiếu CBRR GTGT-TNDN-HĐĐT <FOLDER>` |
| BKMV-NKC 133 | `lam-sach-cd1-mst-hoa-don` | `Đối chiếu BKMV vs HĐĐT vs Nợ 133 <FOLDER>` |
| NCC | `doi-chieu-ncc-mua-vao-rui-ro` | `Đối chiếu NCC F0 chuẩn VPT <FOLDER>` |
| TNCN | `tong-hop-tncn-da-nguon` | `Tổng hợp TNCN <MST> <FOLDER>` |
| Loại lương chủ | `loai-luong-chu-dntn-tnhh-mtv` | `Xét loại lương chủ DNTN/TNHH MTV <FOLDER>` |
| 511-632 | `doi-chieu-511-632` | `Đối chiếu 511-632 skill mới <FOLDER>` |
| XNT | `phan-tich-xnt-kho` | `Phân tích XNT kho <FOLDER>` |
| Giá thành | `phan-tich-gia-thanh-dinh-muc` | `Phân tích giá thành/định mức <FOLDER>` hoặc `Cơ cấu GV thương mại <FOLDER>` |
| Công nợ/TM | `phan-tich-cong-no-tien-mat` | `Quét 111, cụm cùng ngày NCC và công nợ 131/331 <FOLDER>` |
| KQ3 2 sheet + bản gửi NNT | `giai-doan-3-hoan-chinh-ho-so` | `Lệnh 3: KQ3 2 sheet đủ 80 QT + 28 TC và bản gửi NNT <FOLDER>` |
| Đề cương | `giai-doan-3-hoan-chinh-ho-so` | `Lập đề cương từ KQ3 <FOLDER>` |

---

## Nguyên tắc tốc độ

1. **Không chờ đủ mới chạy** - chạy module nào đủ đầu vào trước.
2. **Lệnh lẻ ghi đúng sheet KQ** - Bước 2/3/4 vào KQ2.1; Bước 5-8 vào KQ2.2; không xuất tệp chuyên đề `Tong_hop_*` / `Doi_chieu_511_632_*` làm sản phẩm giao.
3. **Thiếu thì ghi thiếu** trên sheet/báo cáo; không để 0 giả.
4. **Song song:** sau Bước 1 có thể giao đồng thời Bước 2+3+4 cho vai `phan-tich-vien-cqt`; Bước 5+6+8 cho vai `phan-tich-vien-so-cty`.
5. **Chốt KQ3** chỉ khi 28 TC đủ 7 cột trên sheet `Danh_gia_28_tieu_chi_rui_ro` và các sheet KQ có số thật hoặc nhãn thiếu nguồn rõ ràng.
