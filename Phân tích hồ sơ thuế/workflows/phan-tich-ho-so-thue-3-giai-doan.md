---
type: workflow
name: Phân tích hồ sơ thuế 3 giai đoạn
slug: phan-tich-ho-so-thue-3-giai-doan
status: active
group: Tài chính
description: "Chuẩn hóa, Lệnh 1-3 (KQ3 + bản gửi NNT), bổ sung sau bóc tách, kiểm tra độc lập, chép kết quả; mỗi bước gọi script có sẵn."
steps:
  - agent: chuyen-vien-du-lieu-dau-vao
    task: "Chuẩn hóa đầu vào. Đọc {{input}}: thư mục tuyệt đối, MST, tên, kỳ, loại hình, chủ sở hữu. Thiếu loại hình hoặc kỳ thì DỪNG hỏi cán bộ. Cấu hình phải trỏ bản tờ khai, BCTC nộp sau cùng và ghi rõ ở ghi_chu_nguon. Không viết script riêng cho công ty: bố cục sổ mới thì thêm nhánh vào bộ đọc chung. Skill chuan-hoa-so-dau-vao: tổ chức cây 4 bước nếu chưa chuẩn (không sửa, không xóa tệp gốc), lập ket-qua/<TEN>_<MST>/cau_hinh_ho_so.json cho đúng công ty (không chép cấu hình của công ty khác), chạy python skills/chuan-hoa-so-dau-vao/scripts/kiem_doc.py <cau_hinh>. Còn LỖI đọc thì DỪNG, nêu tệp và cột, báo cán bộ: bộ đọc phần mềm kế toán mới phải sửa mã. Trả đường dẫn cấu hình."
  - agent: thu-ho-so-kiem-ke
    task: "Lệnh 1 với cấu hình từ {{prev}}: python skills/giai-doan-1-kiem-ke-danh-gia/scripts/lap_kq1.py <cau_hinh> --ver v1 (đã có thì tăng ver). Rồi python skills/giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts/so_lan_nop.py <cau_hinh> --ver v1 (thêm --moc khi {{input}} có ngày công bố kiểm tra). Không tự điền tay mẫu. Trả mức A-E, IN còn thiếu, các kỳ nộp lại có chỉ tiêu chính thay đổi."
  - agent: truong-phong-phan-tich-ho-so
    task: "Đọc KQ1.3 và So_sanh_lan_nop từ {{prev}}. Công bố mức A-E (không chặn GĐ2, GĐ3), IN còn thiếu, kỳ công ty đã nộp lại. Không tự kiểm kê lại. Chuyển tiếp đường dẫn cấu hình."
  - agent: chuyen-vien-du-lieu-dau-vao
    task: "Chuẩn hóa dữ liệu với cấu hình từ {{prev}}: (1) MST theo BT6 bằng skill lam-sach-cd1 khi bảng kê có MST sai dạng. (2) python skills/tong-hop-hddt-bang-ke-4-sheet/scripts/tong_hop_bang_ke.py <cau_hinh> (thiếu một nguồn: ô trống, không điền 0). (3) Có sổ nhật ký chung: python skills/nhat-ky-chung-chuan-hoa/scripts/nkc.py <cau_hinh>, kiểm đủ dòng và tổng Nợ, Có; không có thì ghi thiếu nguồn và đi tiếp. Khai đường dẫn tệp tổng hợp vào nguon.bang_ke nếu HĐĐT không phủ đủ kỳ (co_so_mua: bang_ke)."
  - agent: phan-tich-vien-cqt
    task: "Lệnh 2: python skills/giai-doan-2-phan-tich-du-lieu-co-quan-thue/scripts/lap_kq2.py <cau_hinh> --ver v1 (lập cả KQ2.1, KQ2.2; đã có thì tăng ver). Đối khớp doanh thu, giá vốn, kho với BCTC; lệch lớn bất thường thì dừng, báo nghi lỗi đọc. Viết phần KQ2.1 của nhan_xet_kq2.json trong thư mục kết quả: chỉ nêu số lấy từ sheet, gọi là điểm cần xác minh, không ghi mức rủi ro."
  - agent: phan-tich-vien-so-cty
    task: "Hoàn tất KQ2.2 từ {{prev}}: viết phần KQ2.2 của nhan_xet_kq2.json (511-632, kho, giá thành, công nợ tiền mặt). Có báo cáo tồn kho dạng Mã vt: python skills/phan-tich-xnt-kho/scripts/ton_kho_lau.py <cau_hinh> --ghi. Rồi python skills/phan-tich-ho-so-thue/scripts/dien_giai_kq2.py ghi <tệp KQ2> --nhan-xet nhan_xet_kq2.json --ngay <ngày> cho từng tệp KQ2. Ghi rõ: cần mở Excel tính lại và lưu."
  - agent: phan-tich-vien-so-sach-dn
    task: "Lệnh 3 luôn chạy sau Lệnh 2, gồm KQ3 nội bộ rồi bản gửi công ty. (1) python skills/giai-doan-3-hoan-chinh-ho-so/scripts/lap_kq3.py <cau_hinh> --ver v1 (đã có thì tăng ver). Ra KQ3 kết luận (80 quy tắc, 28 tiêu chí), dấu hiệu bất thường, giải trình 10 sheet (nội bộ). Đọc kỳ nộp lại trong So_sanh_lan_nop và nêu ở cột ghi chú của quy tắc liên quan. Không ghi đè bản cũ. (2) python skills/phan-tich-ho-so-thue/scripts/bo_dung/chay.py <cau_hinh> --thu <thư mục thử> trước, xem số, rồi chạy không có --thu. Thêm Boc_tach_TNDN, Boc_tach_Cau_thanh vào KQ3 kết luận và lập KQ3_Gui_NNT_Giai_trinh (tệp gửi công ty, không thông tin nội bộ). Ghi tep_ket_qua.kq3_ban_gui. Thiếu sổ thì ghi thiếu nguồn. (3) python skills/phan-tich-ho-so-thue/scripts/kiem_ban_gui.py <bản gửi>. Trả đường dẫn các tệp. Không gọi chay_ho_so.py khi chỉ chạy Lệnh 3."
  - agent: phan-tich-vien-so-sach-dn
    task: "Bổ sung sau bóc tách, chỉ chạy khi có điều kiện, lỗi hoặc không áp dụng thì ghi rõ lý do (xem mục Bổ sung phát hiện trong skill giai-doan-3-hoan-chinh-ho-so để lấy đủ tham số): (1) So_sanh_lan_nop có chỉ tiêu chính thay đổi: bo_sung_nop_lai.py <cau_hinh> --gui <bản gửi>. (1b) Luôn chạy sau (1): bo_sung_ncc_tncn.py <cau_hinh> (hóa đơn người bán F0, không hoạt động tại địa chỉ, ngừng chưa hoàn thành thủ tục, tạm ngừng; lao động thu nhập nhiều nơi; câu doanh thu, công nợ, hóa đơn lệch tiền, bảo hiểm, vay, tài sản); rồi doi_chieu_cau_hoi.py <cau_hinh> trước khi giao, đọc hết dòng BỎ QUA. Chạy lại hồ sơ đã có cấu hình: một lệnh chay_ho_so.py <cau_hinh> thay cho từng bước. Trước doi_chieu_cau_hoi.py luôn chạy gop_sheet_ban_gui.py <cau_hinh> --ver vN để bản gửi chỉ còn các sheet nội dung chính A-F. (2) Doanh nghiệp thương mại có sổ chi tiết TK 156: bo_sung_nhap_truoc.py <cau_hinh> --gui <bản gửi>. (3) Có sổ kho: ton_kho_lau.py <cau_hinh> --ghi, rồi python skills/phan-tich-ho-so-thue/scripts/danh_gia_mat_hang_nxt.py khi cần đánh giá mặt hàng. (4) Cán bộ yêu cầu Bang tinh: python thu-muc-mau-ho-so-doanh-nghiep/dien_bang_tinh.py <thư mục kết quả> (từ phôi gốc, không ghi vào phôi). Các script (1), (2) nằm ở skills/giai-doan-3-hoan-chinh-ho-so/scripts/."
  - agent: kiem-tra-doc-lap
    task: "Kiểm tra độc lập: python skills/kiem-tra-cong-ho-so/scripts/kiem_doc_lap.py <cau_hinh>. Đọc báo cáo _kiem/Kiem_doc_lap_*.xlsx: xử lý từng CẢNH BÁO (là phát hiện đã có trong KQ, lỗi dữ liệu, hay bỏ qua có lý do); với mỗi phát hiện CHƯA KIỂM ĐƯỢC, dò tay từ tệp gốc theo cột chứng cứ nếu làm được, không thì để nguyên. Không sửa số. Trả kết luận ĐƯỢC GIAO, GIAO KÈM LƯU Ý hoặc KHÔNG GIAO kèm đường dẫn báo cáo."
  - agent: truong-phong-phan-tich-ho-so
    task: "Nếu {{prev}} kết luận KHÔNG GIAO: không chốt, chỉ nêu lỗi cần sửa. Ngược lại: python skills/phan-tich-ho-so-thue/scripts/chep_ket_qua.py <cau_hinh> (xem trước) rồi thêm --ghi; báo tệp đã chép, đã đưa vào sao-luu, tệp bị bỏ qua vì đang mở hoặc cán bộ đã sửa. Chốt: đường dẫn KQ1.1-KQ3, bản gửi công ty (chỉ tệp Gui_NNT gửi đi), 5-10 trọng tâm từ KQ3 (ghi thêm DOC_TRUOC.md trong thư mục kết quả: lệnh đã chạy, phiên bản hiện hành, tệp được gửi công ty), hồ sơ còn thiếu, kỳ đã nộp lại, các lưu ý của bước kiểm tra. Font Times New Roman; số tiền dấu chấm nghìn."
updated: 2026-12-15
---
Chuỗi cho một doanh nghiệp, theo bộ mẫu v1.4 vòng 2. Mỗi bước gọi script có sẵn với `cau_hinh_ho_so.json` của đúng công ty; không điền tay mẫu.

Đầu vào bắt buộc trong {{input}}: thư mục tuyệt đối của DN, MST, kỳ kiểm tra. Tên, loại hình, chủ sở hữu (để loại lương chủ DNTN, TNHH một thành viên cá nhân), ngày công bố kiểm tra nếu có.

Quy tắc không có phép tính đã chạy phải ghi CHƯA_TRIỂN_KHAI, không ghi ĐÃ_CHẠY.

Nguyên tắc: thư mục nguồn chỉ đọc; không xóa, bản cũ vào `sao-luu`; không ghi đè (đổi `--ver`). Mức A-E không chặn GĐ2, GĐ3. Thiếu nguồn: ô trống, không điền 0. KQ2 chỉ nêu số và điểm cần xác minh; kết luận mức, điểm chỉ ở KQ3.

Bước cần người: mở Excel tính lại và lưu sau bước 6 (KQ2) và bước 7 (Lệnh 3 / bản gửi; agent không mở được Excel thì báo cán bộ); phần mềm kế toán mới làm bước 1 báo LỖI đọc thì phải sửa bộ đọc trước.

Bổ sung sau khi đã giao (tô đỏ, không dựng lại): xem mục "Bổ sung phát hiện sau khi đã giao" trong skill `giai-doan-3-hoan-chinh-ho-so`.

Playbook: `skills/phan-tich-ho-so-thue/playbook-3-giai-doan.md`. Trước khi chạy: đọc `skills/phan-tich-ho-so-thue/so-nguyen-tac.md` và `references/bieu-mau-bo-sung.md`.

Workflow đang `status: active`. Chạy từng DN khi có thư mục tuyệt đối, MST và kỳ. Không tự chạy hàng loạt.
