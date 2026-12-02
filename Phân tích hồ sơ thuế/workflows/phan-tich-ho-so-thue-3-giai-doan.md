---
type: workflow
name: Phân tích hồ sơ thuế 3 giai đoạn
slug: phan-tich-ho-so-thue-3-giai-doan
status: active
group: Tài chính
description: "Chuỗi Lệnh 1-3 quy trình 1.4 vòng 2: KQ1 rồi KQ2.1/KQ2.2 rồi KQ3 + phụ lục GĐ3; phòng 7 vai."
steps:
  - agent: thu-ho-so-kiem-ke
    task: "Lệnh 1. Đọc {{input}}: folder tuyệt đối, MST, tên DN, kỳ kiểm tra, loại hình nếu có. Tổ chức cây 4 bước nếu chưa chuẩn. Sao mẫu KQ1.1 KQ1.2 KQ1.3 rồi điền IN00-IN05/IN08-IN14 (IN07 không ở KQ1.1; IN05 có Loai_dong; IN02 đủ mua+bán). Xuất KQ1.1, KQ1.2, KQ1.3 v1. Kết luận mức A-E. Không phân tích rủi ro, không xóa nguồn."
  - agent: truong-phong-phan-tich-ho-so
    task: "Đọc KQ1.3 từ {{prev}}. Công bố mức A-E. Mức không chặn GĐ2/GĐ3. Ghi rõ IN còn thiếu. Lệnh tiếp: chuẩn hóa dữ liệu đầu vào rồi Lệnh 2 (KQ2.1 + KQ2.2) rồi Lệnh 3. Không tự kiểm kê lại."
  - agent: chuyen-vien-du-lieu-dau-vao
    task: "Chuẩn hóa dữ liệu: (0) Skill chuan-hoa-so-dau-vao: lập cau_hinh_ho_so.json cho đúng công ty, chạy kiem_doc.py; còn LỖI thì dừng và báo, ghi nguồn LỆCH, THIẾU. (1) Gộp HĐĐT + bảng kê + NLĐ → KQ1.1!IN01,IN05 và KQ1.2!IN02. (2) Chuẩn hóa MST (BT6): 10 chữ giữ; 9 chữ thêm 0 (602996707→0602996707); 12/13 chữ thêm dấu (602996707001→0602996707-001). Dùng skill lam-sach-cd1 → Doi_chieu_BT5_BT9_<MST>_<KY>.xlsx. (3) Dùng skill tong-hop-hddt-bang-ke-4-sheet xuất 1 file 4 sheet riêng Tong_hop_HDDT_BangKe_<MST>_<KY>.xlsx (HDDT Mua/Bán, Bảng kê Mua/Bán, 100% dòng, MST chuẩn). Thiếu 1 nguồn: ô trống, không điền 0. (4) Khi có sổ nhật ký chung trong 2.1: chạy skill nhat-ky-chung-chuan-hoa ngay trong bước này, xuất NHAT_KY_CHUNG_<MST>_<KY>.xlsx, kiểm đủ dòng và tổng Nợ/Có; không có sổ thì ghi thiếu nguồn và đi tiếp. Không đợi giao riêng."
  - agent: phan-tich-vien-cqt
    task: "Lệnh 2 phần KQ2.1. Sao mẫu KQ2.1. Lập IN07; điền GTGT, NCC 100% (giữ HD04), TNCN, EBITDA; Tong_hop_co bằng công thức. Được phép nhận xét module 3.4. Không ghi mức rủi ro/điểm/đề cương toàn hồ sơ. Ô thiếu nguồn để trống. Một phiên bản mới của KQ2.1. Chưa có KQ1 thì dừng."
  - agent: phan-tich-vien-so-cty
    task: "Lệnh 2 phần KQ2.2. Sao mẫu KQ2.2. Điền KQ2_511_632 (tổng hợp năm + đánh giá tuân thủ) và KQ2_511_632_Chi_tiet (bán dưới giá); kho; giá thành; công nợ tiền mặt (K5, P23). Nhận xét module 3.4. Không có sổ: ô trống, không suy từ tờ khai. Tong_hop_co bằng công thức. Một phiên bản mới của KQ2.2."
  - agent: phan-tich-vien-so-sach-dn
    task: "Lệnh 3 luôn chạy sau Lệnh 2, kể cả mức A/B. Sao KQ3: sheet KQ3 80 quy tắc + sheet Danh_gia_28_tieu_chi_rui_ro. Thiếu nguồn: KHÔNG_ĐỦ_DỮ_LIỆU / Chưa kết luận, cột AA. Chống trùng T1-T10. Xuất thêm KQ3_Danh_gia_Dau_hieu_Bat_thuong và KQ3_NNT_Giai_trinh_Chi_tiet (10 sheet có số liệu thật). Áp Q14-Q20. Không ghi đè bản cũ."
  - agent: phan-tich-vien-so-sach-dn
    task: "Sau KQ3 (N09, N10), theo references/boc-tach-tndn-va-ban-gui-nnt.md của skill phan-tich-ho-so-thue: thêm sheet Boc_tach_TNDN và Boc_tach_Cau_thanh vào KQ3 kết luận; lập bản gửi công ty là tệp riêng, gộp sheet theo nội dung, không có thông tin nội bộ, chạy kiem_ban_gui.py. Dùng scripts/bo_dung/chay.py với cau_hinh_ho_so.json của đúng công ty đang làm (chạy --thu trước). Thiếu sổ thì ghi thiếu nguồn và chuyển tiếp. Trả lại đường dẫn các tệp KQ của {{prev}} cùng tệp mới."
  - agent: kiem-tra-doc-lap
    task: "Kiểm bộ kết quả từ {{prev}} trước khi chốt: chạy cổng kiểm (skill kiem-tra-cong-ho-so) với cau_hinh_ho_so.json trong thư mục kết quả, dò lại 10 phát hiện điểm cao từ tệp gốc (Q12); đối tổng sheet cấu thành với sheet bóc tách và rà bản gửi công ty. Không sửa số. Trả bảng đối chiếu, đường dẫn báo cáo cổng kiểm, và kết luận ĐƯỢC GIAO, GIAO KÈM LƯU Ý hoặc KHÔNG GIAO; kèm lại đường dẫn KQ của bước trước."
  - agent: truong-phong-phan-tich-ho-so
    task: "Nếu bước kiểm tra độc lập ở {{prev}} kết luận KHÔNG GIAO thì không chốt, chỉ nêu lỗi cần sửa. Chốt: đường dẫn KQ1.1-KQ3 và 2 file phụ GĐ3, tổng cột W theo sắc thuế, 5-10 trọng tâm từ KQ3, hồ sơ còn thiếu. Sheet 28 tiêu chí nằm trong KQ3 là chuẩn. Từ chối sheet PL, workbook trọn gói, mẫu 01-07, Master 8 sheet tách ngoài. Font Times New Roman. Số tiền dấu chấm nghìn, phẩy lẻ."
updated: 2026-12-01
---
Chuỗi Lệnh 1 rồi Lệnh 2 rồi Lệnh 3 cho một doanh nghiệp, theo bộ mẫu v1.4 vòng 2.

Phòng làm việc gọn **7 vai**: Kiểm kê hồ sơ (GĐ1), Chuẩn hóa dữ liệu, Đối chiếu dữ liệu thuế (KQ2.1), Soát sổ sách công ty (KQ2.2), Kết luận rủi ro (GĐ3), Kiểm tra độc lập, Trưởng phòng điều phối.

Đầu vào bắt buộc trong {{input}}: folder tuyệt đối của DN, MST, kỳ kiểm tra. Tên DN và loại hình nếu có thì ghi luôn.

Mức A-E không chặn GĐ2/GĐ3. Thiếu nguồn: ô trống, không điền 0; quy tắc ghi TREO hoặc KHÔNG_ĐỦ_DỮ_LIỆU. KQ2 được nhận xét module 3.4; kết luận mức/điểm chỉ ở KQ3.

Playbook: `skills/phan-tich-ho-so-thue/playbook-3-giai-doan.md`.

Trước khi chạy: đọc `skills/phan-tich-ho-so-thue/so-nguyen-tac.md` và `references/bieu-mau-bo-sung.md` của cùng skill. Nhật ký chung chạy trong bước chuẩn hóa dữ liệu (N05).

Workflow đang `status: active`. Chạy từng DN khi có folder tuyệt đối, MST và kỳ. Không tự chạy hàng loạt.
