# Vina Minh Phát - cách dựng lại kết quả (01/12/2026)

Chạy theo thứ tự; mỗi lệnh dùng `cau_hinh_ho_so.json` trong thư mục này. Không ghi đè: đổi `--ver`.

1. `lap_kq1.py` (giai-doan-1), `lap_kq2.py` (giai-doan-2), `lap_kq3.py` (giai-doan-3).
2. `phan-tich-ho-so-thue/scripts/bo_dung/chay.py`: thêm Boc_tach_TNDN, Boc_tach_Cau_thanh vào KQ3 và lập bản gửi công ty. Dựng lại KQ3 thì phải chạy lại bước này.
3. Sau mỗi bước: mở Excel tính lại, lưu. Bản gửi: chạy `kiem_ban_gui.py`.

Tệp gửi công ty: chỉ `KQ3_Gui_NNT_Giai_trinh_*.xlsx`. Không gửi tệp `KQ3_NNT_Giai_trinh_Chi_tiet_*`.

Cập nhật 02/12/2026: sau bước 2 chạy thêm `giai-doan-3-hoan-chinh-ho-so/scripts/bo_sung_nhap_truoc.py <cfg> --gui <bản gửi> --ver v2` (BS01, tô đỏ).
Bản hiện hành: KQ3 kết luận v2, dấu hiệu v2, `Gui_NNT_Giai_trinh_*_v2.xlsx` (tệp duy nhất gửi công ty). Không gửi tệp `NNT_Giai_trinh_Chi_tiet_*`.
