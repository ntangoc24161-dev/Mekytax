# Hồ sơ THÀNH SEN 3603403068, kỳ 2024-2025

Bộ trong thư mục này là **bộ chính thức** (cán bộ chốt 30/11/2026).

- Bản hiện hành: KQ1.1-KQ1.3, KQ2.1, KQ2.2 (v2, sửa tại chỗ) và 3 tệp KQ3 **v9** (v9 thêm TN20; TN18 theo N06 từ v8). KQ3 v2-v8 là lịch sử, không dùng.
- Kiểm lại phát hiện điểm cao: `KQ3_Kiem_lai_Q12_v7_...xlsx`.
- Bộ ở thư mục `4. KET QUA PHAN TICH` trên ổ G: là bản tham khảo cũ, số liệu khác; không sửa, không dùng để kết luận.
- Nguyên tắc đã chốt cho hồ sơ này: BCTC 2025 dùng bản công ty ký 15/09/2026; nhà cung cấp mua vào chỉ so sheet F0.
- `_script/`: mã đã dùng. Là mã làm việc theo hồ sơ này, chưa phải công cụ dùng chung. Nhiều tệp sửa dữ liệu tại chỗ và chỉ chạy MỘT lần; đọc đầu tệp trước khi chạy.

## Cổng kiểm

Chạy trước khi giao hoặc sau khi sửa số: skill `kiem-tra-cong-ho-so`, cấu hình `cau_hinh_ho_so.json`, chuẩn vàng `chuan_vang.json` (chốt theo KQ3 v9, DT02 chưa kiểm độc lập). Báo cáo ở `_kiem/`.

- Đối chiếu nhật ký chung với sổ cái: `NKC_Doi_chieu_3603403068_2024-2025.xlsx`.
- Tệp `KQ3_Kiem_lai_Q12_v7` kiểm cho v7; v8 chỉ khác TN18 (v9 chỉ thêm TN20), số kiểm từ sổ quỹ gốc (1.834.030.478, 23 phiếu) nằm sẵn trong tệp đó.

## Ghi chú TN20 và thuế suất (30/11/2026)
- TN20: khấu hao khớp TK 214, không phát hiện. Cần xem: 2 khoản từ 30 triệu ghi công cụ dụng cụ ('Điện thoại', 'Máy tính', 2025); đăng ký xe Hilux; mục đích sử dụng tài sản.
- Từ kỳ 2025 xét thuế suất 17% (doanh thu 2024 trong khoảng trên 3 đến 50 tỷ); tờ khai ghi 20% và khai lỗ. Chưa kiểm điều kiện quan hệ liên kết. Xem skill `giam-thue-tndn`.

## Diễn giải trong KQ2.1, KQ2.2 (30/11/2026)
- Cuối mỗi sheet có khối Diễn giải, Nhận xét, Nội dung cần kiểm tra. Chữ viết tay theo số hiện tại: số đổi thì phải rà lại.
- Dựng lại KQ2 sẽ mất khối này: chạy `python _script/gd2/dien_giai.py .` rồi mở Excel tính lại, lưu.
- Bản trước khi thêm: `sao-luu/kq2_truoc_dien_giai_20261130`.

## Sheet Boc_tach_TNDN trong KQ3_Ket_luan v9 (30/11/2026)
- Cán bộ chọn: ba mức cộng riêng; chia năm theo phần đã vào giá vốn (ước tính theo tỷ lệ, ô vàng sửa được); mục chi phí theo cách công ty kê khai trên 03-1A; doanh thu cả hai loại.
- Sổ mua hàng, nhật ký chung không ghi mã hợp đồng: cần công ty cung cấp bảng phân bổ để thay tỷ lệ.
- Dựng lại KQ3 sẽ mất sheet: chạy `_script/gd2/lay.py data.pkl` rồi `_script/gd2/boc_tach.py data.pkl <KQ3> <KQ2.2>`.
- Bản trước khi thêm: `sao-luu/kq3_truoc_boc_tach_20261130`.

- Sheet `Boc_tach_Cau_thanh` (cấu thành từng khoản): chạy sau boc_tach.py bằng `_script/gd2/cau_thanh.py data.pkl <KQ3> <KQ2.1> <KQ2.2>`. Bản trước: `sao-luu/kq3_truoc_cau_thanh_20261130`.

## Bản gửi công ty (01/12/2026)
- `KQ3_Gui_NNT_Giai_trinh_..._v2.xlsx`: hướng dẫn, danh mục 24 câu, 6 sheet theo nội dung (A đến F). Dùng bản này để gửi; tệp `KQ3_NNT_Giai_trinh_Chi_tiet` chỉ dùng nội bộ (có thông tin F0).
- Dựng lại: `_script/gd2/lay.py data.pkl` rồi `_script/gd2/gui_nnt.py data.pkl . <tệp xuất>`. Dựng lại sẽ mất nội dung công ty đã điền.
- v1 (24 sheet phụ lục) đã chuyển vào `sao-luu/ban_gui_v1_20261201`.
- Hai lỗi ở sheet Boc_tach_* đã sửa 01/12: lãi vay 2024 lấy số thuần 236.822.333; Oanh Hải (sổ mua hàng bỏ trống MST) đã vào nhóm nhà cung cấp trạng thái bất thường. Bản trước: `sao-luu/kq3_truoc_sua_hai_loi_20261201`.
