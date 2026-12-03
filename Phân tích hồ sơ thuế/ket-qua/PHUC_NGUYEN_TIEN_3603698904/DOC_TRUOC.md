# Phúc Nguyên Tiến - cách dựng lại kết quả (03/12/2026)

Mỗi lệnh dùng `cau_hinh_ho_so.json` trong thư mục này. Không ghi đè: đổi `--ver`.

1. `lap_kq1.py`, `lap_kq2.py`, `lap_kq3.py`.
2. Viết nhận xét `nhan_xet_kq2.json`, chạy `dien_giai_kq2.py ghi` cho KQ2.
3. `phan-tich-ho-so-thue/scripts/bo_dung/chay.py`: thêm bóc tách vào KQ3 và lập bản gửi. Dựng lại KQ3 thì chạy lại bước này.
4. Mở Excel tính lại; bản gửi chạy `kiem_ban_gui.py`.

Bản hiện hành (03/12/2026, BCTC 2023, 2024 theo bản nộp lại): KQ1, KQ2 v6; KQ3 kết luận v8 và dấu hiệu v8 (v7 dựng lại + bóc tách, v8 thêm BS02 nộp lại tờ khai); giải trình chi tiết v7. Tệp gửi công ty: chỉ `KQ3_Gui_NNT_Giai_trinh_*_v3`. Không gửi `KQ3_NNT_Giai_trinh_Chi_tiet_*`.

5. Sau bước 3: `bo_sung_nop_lai.py <cau_hinh> --gui <bản gửi> --ver <v> --ver-gui <v>` (BS02). Trước khi giao: `kiem_doc_lap.py`, rồi `chep_ket_qua.py --ghi`.
