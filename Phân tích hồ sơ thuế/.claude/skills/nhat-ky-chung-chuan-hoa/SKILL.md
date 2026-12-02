---
name: Chuẩn hóa Sổ nhật ký chung (NKC)
description: Chuẩn hóa sổ NKC từ .xls DN, kiểm đủ dòng và tổng Nợ/Có, cân chứng từ theo cặp đối ứng, gắn cờ bất thường, đối chiếu sổ cái.
group: Tài chính
updated: '2026-11-30'
---

# Chuẩn hóa Sổ nhật ký chung (NKC)

Đưa sổ NKC (mẫu S03a-DN, hình thức Nhật ký chung) từ file .xls của DN thành một workbook phẳng, kiểm được độ trung thực so với file gốc, rồi gắn cờ các chứng từ cần giải trình. Không kết luận thuế từ NKC một mình; kết quả là đầu vào cho BT8/BT9 của [[lam-sach-cd1-mst-hoa-don]] và cho KQ2/KQ3.

## Khi nào dùng

- "chuẩn hóa sổ nhật ký chung", "NKC", "nhật ký chung", "đối chiếu NKC với bảng kê 133", "cân chứng từ", "bút toán tự đối ứng".
- Có file `YYYY_So_nhat_ky_chung.xls` trong `2.1. So ke toan tong hop va chi tiet`.

Không dùng khi chỉ cần MST hoặc HĐ trùng (dùng `lam-sach-cd1-mst-hoa-don`).

## Trong quy trình 3 giai đoạn

Chạy tự động trong bước chuẩn hóa dữ liệu của `phan-tich-ho-so-thue-3-giai-doan` khi hồ sơ có sổ NKC (N05); không cần giao riêng. Đầu ra `NHAT_KY_CHUNG_<MST>_<KY>.xlsx`.

## Đầu vào và cột

- Sheet dữ liệu thường là `Page 1`, header ở dòng chỉ số 7 (0-indexed), dữ liệu từ dòng 8.
- Cột dùng (0-indexed): 0 Ngày hạch toán (text dd/mm/yyyy), 1 Ngày chứng từ, 2 Số chứng từ, 3 Diễn giải, 5 Tài khoản, 8 TK đối ứng, 11 PS Nợ, 12 PS Có.
- Dòng tiêu đề kỳ, dòng "Cộng", "Số dư" bị bỏ khi chuẩn hóa; chỉ giữ dòng có Số chứng từ và TK.
- Chạy Python bằng interpreter của venv `.venv-paddleocr` (có openpyxl, xlrd 2.0.2). Đặt `PYTHONIOENCODING=utf-8` khi in tiếng Việt.

## Quy trình

1. **Chuẩn hóa dòng.** Mỗi dòng bút toán thành một dòng workbook, giữ nguyên Diễn giải và số tiền, thêm cột `Dòng gốc` (số dòng trong .xls) để truy vết. Tách sheet theo năm: `NKC_2024`, `NKC_2025`.
2. **Kiểm độ trung thực (bắt buộc trước khi phân tích).** So với file gốc, cả hai năm:
   - số dòng bút toán bằng nhau;
   - tổng PS Nợ và tổng PS Có bằng nhau trên hai bên và bằng nhau theo năm (Nợ = Có toàn sổ);
   - mỗi dòng có Số CT, TK, và `Dòng gốc` trỏ đúng dòng nguồn.
   Nếu lệch, dừng và sửa bước 1; không phân tích tiếp.
3. **Tổng hợp theo TK.** Tổng PS Nợ/Có theo từng TK và theo tháng (sheet `Tong_hop_TK`). Dùng để đối chiếu với sổ cái ở bước 6.
4. **Cân chứng từ theo cặp đối ứng.** Không cân theo Số CT đơn lẻ. Một chứng từ có thể đối ứng với chứng từ khác: ví dụ phiếu nhập `NK00005` ghi Nợ 152 / Có 1111, còn phiếu chi `PC0001` ghi Nợ 1111 / Có 152. Cách cân:
   - Gom các dòng theo cặp (Số CT, TK, TK đối ứng, số tiền) trong cùng ngày ghi sổ.
   - Cặp đúng là dòng Nợ TK A và dòng Có TK B cùng số tiền, có thể nằm ở hai Số CT khác nhau.
   - Dòng không tìm được cặp sau khi ghép chéo là "không đối ứng", đưa vào danh sách cần giải trình, kèm số tiền.
   - Chỉ kết luận "chứng từ không cân" khi tổng Nợ và Có trong cùng một Số CT khác nhau và không có dòng ở chứng từ khác bù vào.
   Ghi chú: cách cân theo Số CT thuần cho 126 (2024) và 26 (2025) chứng từ "không cân", trong đó 67 và 13 chứng từ chỉ có một dòng. Phần lớn là chứng từ đối ứng chéo, không phải sai sót. Chưa khóa bước này trong workbook hiện tại (xem Trạng thái).
5. **Gắn cờ bất thường.** Đưa vào sheet `Bat_thuong` với loại cờ, ghi rõ lý do:
   - **Bút toán tự đối ứng:** cùng TK ở hai bên của một bút toán (2025: NVK00198, TK 131 cả hai bên, cần giải trình).
   - **Vòng khép kín (round-trip):** nhập kho Nợ 152 / Có 1111 rồi phiếu chi Nợ 1111 / Có 152 cùng số tiền. Có thể là hoàn trả hoặc đảo bút toán; cần chứng từ NCC để xác định.
   - **Chứng từ không cân** sau bước 4.
   Gắn cờ là để kiểm tra, không kết luận sai phạm.
6. **Đối chiếu sổ cái (S03b).** So PS Nợ/Có theo từng TK trong `Tong_hop_TK` với sổ cái `S03b_DN_So_cai` cùng năm. Cột "Đã ghi Sổ Cái" để trống cho đến khi đối chiếu xong; ghi số chênh theo TK.
7. **Báo cáo ngắn.** Số dòng, tổng Nợ/Có, số cờ theo loại, số TK lệch sổ cái, và danh sách cần DN giải trình. Ghi rõ phần nào chưa làm.

## Quy tắc

- Ô thiếu số liệu để trống, không ghi 0.
- Không sửa file gốc .xls; chỉ tạo workbook mới. Không ghi vào `sources/`.
- Mọi số tổng trong báo cáo phải kiểm lại bằng công thức hoặc Python trên file vừa ghi.
- Giữ bản cũ khi tạo bản mới (v2, v3...); không xóa bản trước.

## Script cân chứng từ và đối chiếu sổ cái

Bước 4 và bước 6 chạy bằng script, không làm tay:

```
python scripts/nkc.py "<đường dẫn>/cau_hinh_ho_so.json"
python -m unittest test_nkc        # chạy trong thư mục scripts
```

Cấu hình cần `nguon.nkc` và `nguon.so_cai`. Đầu ra `NKC_Doi_chieu_<MST>_<KY>.xlsx`: `Kiem_tra`, `Khong_doi_ung`, `Doi_chieu_So_Cai`, `Tu_doi_ung`. Script dùng thư viện đọc của skill `kiem-tra-cong-ho-so`.

- Ghép trong cùng ngày ghi sổ: dòng Nợ A đối ứng B với dòng Có B đối ứng A cùng số tiền; phần còn lại so tổng theo cặp tài khoản trong ngày.
- "Chứng từ không tự cân" xét riêng từng số chỉ để tham khảo, KHÔNG phải dấu hiệu sai sót.
- Sổ nhật ký chung khớp sổ cái chỉ cho thấy phần mềm nhất quán, chưa chứng minh nghiệp vụ có thật.

## Trạng thái (cập nhật 2026-11-30)

- Chuẩn hóa, cân chứng từ theo cặp và đối chiếu sổ cái đã chạy được trên một hồ sơ (2.684 và 3.314 dòng; không dòng nào thiếu đối ứng; 64 tài khoản mỗi năm khớp sổ cái).
- Còn phải xem tay: bút toán tự đối ứng và các cặp nhập - chi vòng khép kín (cần chứng từ người bán).
Liên quan: [[lam-sach-cd1-mst-hoa-don]], [[phan-tich-ho-so-thue]].
