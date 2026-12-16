---
name: Chuyển lỗ TNDN 5 năm FIFO
description: "Đối chiếu chuyển lỗ TNDN 5 năm FIFO từ 03/TNDN + PL 03-2A; khóa [C3]; cộng phạt 6,5tr nếu còn lỗ."
group: Tài chính
updated: '2026-12-15'
---
# Chuyển lỗ TNDN 5 năm FIFO

Đối chiếu lỗ TNDN trên tờ khai `03/TNDN` + phụ lục `03-2A`/`03-2`, ghi sheet `CHUYEN LO` làm căn cứ giảm lỗ, rồi chọn một trong hai chế độ khi tăng thu nhập chịu thuế (TNCT) qua kiểm tra: FIFO đúng luật, hoặc khóa `[C3]` kê khai khi user chốt phương án truy thu.

Khi loại chi phí nhưng sau chuyển lỗ năm đó **vẫn còn lỗ** (thuế TNDN phải nộp = 0), **cộng thêm** phạt cố định `6.500.000` đồng, không lấy 20% trên năm đó.

Skill đứng **sau** `nhap-bang-tinh-tu-bao-cao-hdkd` (đã có `KQKDSXKD`/`DTCHEP`) và **trước** `dien-bien-ban-tu-bang-tinh`. Không đổ BBXN/BBKT. Phạt 20% và chậm nộp vẫn do `TINH PHAT`. Khái niệm luật: [[Chuyển lỗ thuế TNDN trong 5 năm]]. Bản đồ ô: `references/map-bang-tinh.md`.

## Khi nào dùng

- "rà soát tờ khai TNDN có chuyển lỗ", "căn cứ luật chuyển lỗ 5 năm", "xác định số lỗ được chuyển".
- "cập nhật Bảng tính số chuyển lỗ", "đưa lỗ năm X-Y về 0", "khóa chuyển lỗ năm lãi".
- "giảm chi phí thì ra thuế TNDN hay chỉ giảm lỗ", "FIFO ăn thêm lỗ khi tăng TNCT".
- "phạt 6,5 triệu khi còn lỗ", "chuyển lỗ không hết", "cộng phạt thủ tục".
- Không dùng để lập bảng kê hóa đơn, tính GTGT, hay điền biên bản.

## Chuẩn bị

1. Thư mục vụ đã có `0. BIEN BAN\Bang tinh.xlsx`. Backup `Bang tinh_backup_before_chuyenlo_YYYYMMDD.xlsx` trước khi ghi.
2. Tờ khai `03/TNDN` từng năm trong kỳ, **kỳ cuối / lần nộp sau cùng** (`soLan` cao, loại B thắng C khi soLan cao hơn, `ngayNop` mới hơn) kèm PL `03-2A` hoặc `03-2`.
3. User xác nhận năm trước kỳ kiểm tra đã giảm hết lỗ hay còn chuyển sang. Không tự zero.
4. Đọc header hàng thật của `CHUYEN LO` và khối chuyển lỗ trên `DTCHEP` (thường quanh `C351:D355`). Không tin index hàng/cột cứng.

## Quy trình

### A. Nguyên tắc pháp lý (áp mọi vụ)

Căn cứ Luật TNDN, Thông tư 78/2014/TT-BTC và Thông tư 96/2015/TT-BTC:

1. **Toàn bộ và liên tục.** Năm quyết toán lỗ thì chuyển toàn bộ số lỗ vào TNCT (đã trừ thu nhập miễn thuế) của những năm tiếp theo, không được bỏ một năm lãi để giữ lỗ cho năm sau.
2. **Tối đa 5 năm liên tục**, tính từ năm tiếp theo năm phát sinh lỗ. Ví dụ lỗ 2021 hạn chuyển 2022-2026; hết 2026 phần còn lại mất quyền từ 2027.
3. **Trần từng năm.** Số chuyển trong một năm không vượt TNCT năm đó. Chuyển lỗ chỉ đưa thu nhập tính thuế về 0, không đẻ lỗ mới.
4. **FIFO.** Năm lãi lấy lỗ còn hạn theo thứ tự năm phát sinh cũ trước. Hết hạn của một năm thì phần dư năm đó = 0, không lấy lỗ năm sau lấp phần đã hết hạn.
5. **Giảm lỗ qua kiểm tra.** Loại chi phí năm lỗ chỉ làm giảm lỗ phát sinh / lỗ còn chuyển của đúng năm đó. Chưa ra thuế TNDN phải nộp nếu năm đó vẫn lỗ sau kiểm tra.
6. **Năm lãi.** Loại chi phí làm tăng TNCT. Chế độ mặc định: FIFO tiếp tục ăn lỗ còn hạn (kể cả phần dư năm gốc vẫn còn hạn đúng năm đó). Chế độ khóa `[C3]`: chỉ khi user chốt, xem mục D.
7. **Phạt cố định khi chuyển lỗ không hết.** Loại chi phí hợp lệ nhưng sau FIFO năm đó vẫn còn lỗ (thuế TNDN phải nộp = 0): **không phạt 20%** trên năm đó. Cộng thêm **một khoản `6.500.000` đồng** (phạt khai sai không làm thiếu thuế: khoản 3 Điều 16 NĐ 125/2020/NĐ-CP, khoản 5 Điều 1 NĐ 310/2025/NĐ-CP). Khoản này **cộng thêm** vào tổng phạt, không thay phạt 20% của năm có thiếu thuế. Một khoản cho cả hồ sơ, không nhân theo số năm, trừ khi user chốt khác. Dư lỗ sau khi đã chuyển tối đa `min(TNCT, lỗ còn hạn)` trên tờ khai gốc **không** phải hành vi này.

### B. Đọc tờ khai, lập bảng theo dõi

Với mỗi năm trong kỳ, lấy:

| Nguồn | Chỉ tiêu | Dùng làm |
| :--- | :--- | :--- |
| 03/TNDN | `[C1]` | TNCT kê khai |
| 03/TNDN | `[C3]` / `[C3a]` | Số đã chuyển lỗ năm đó |
| 03/TNDN | `[C4]` | Thu nhập tính thuế sau chuyển lỗ |
| PL 03-2A / 03-2 | theo năm gốc | Lỗ phát sinh, đã chuyển năm này, còn chuyển kỳ sau, cột hết hạn |

Lập một hàng một năm gốc:

- Lỗ phát sinh = `-min([C1], 0)` của năm gốc (hoặc số PL nếu khớp).
- Hạn 5 năm = năm gốc + 1 đến năm gốc + 5.
- Đã chuyển trong kỳ = tổng `[C3]` các năm lãi lấy từ đúng năm gốc đó trên PL.
- Hết hạn đến hết năm cuối kỳ = phần dư của năm gốc khi năm cuối kỳ = năm gốc + 5.
- Còn chuyển từ năm sau kỳ = lỗ còn hạn sau năm cuối kỳ, trừ phần đã chuyển.

Cột `[6]` trên XML "còn chuyển kỳ sau" **không** đồng nghĩa còn quyền: PL 2025 vụ Thanh Thanh Phương vẫn ghi dư lỗ 2020 `168.851.507` trong khi hạn 2020 đã hết sau 2025.

Tờ khai năm giữa kỳ có thể kê bổ sung lỗ năm cũ (2017-2018 xuất hiện từ tờ 2022). Nếu chưa từng được chuyển và đã hết hạn, ghi 0 quyền chuyển, ghi chú "kê trên PL nhưng hết hạn".

### C. Ghi sheet `CHUYEN LO` và neo `DTCHEP`

1. Năm trước kỳ mà user xác nhận đã giảm hết lỗ: đưa TNCT / lỗ phát sinh các hàng đó về `0`, ghi chú *"Đã giảm hết lỗ qua kiểm tra kỳ trước"*. Không xóa công thức hàng năm trong kỳ.
2. Năm trong kỳ: neo số kê khai từ bước B. `[C3]` năm lãi ghi vào ô chuyển lỗ kê khai trên `DTCHEP` (vd `C352`).
3. Cột **Số giảm lỗ qua KT** lấy từ cột chênh lệch chi phí trên `DTCHEP` (cột `E` các năm lỗ). Công thức tự tính lỗ còn chuyển sau KT.
4. Ghi openpyxl xong **bắt Excel COM `CalculateFull`** rồi mới đọc `data_only`. Cache công thức bị xóa sau lần ghi không `data_only`.
5. Không đụng `TONG HOP`, sổ JAVIS PRO, `BANG KE KO HOP LE` trong lượt này.

### D. Hai chế độ khi tăng TNCT năm lãi

**Chế độ 1 - FIFO đúng luật (mặc định).** Thu nhập FIFO của năm lãi = TNCT sau kiểm tra (`DTCHEP` cột kiểm tra, vd `D351`). Phần tăng TNCT ăn nốt lỗ còn hạn, năm gốc cũ trước. Ví dụ 2025 tăng 46 triệu mà dư lỗ 2020 còn hạn đúng 2025 thì 46 triệu đó ăn 2020 trước, không nhảy sang 2021-2024.

**Chế độ 2 - Khóa `[C3]` kê khai (chỉ khi user chốt phương án truy thu TNDN).** Giữ số chuyển lỗ năm lãi = số DN đã kê (`D352='=C352'`). Trên `CHUYEN LO`, trần thu nhập FIFO năm đó là `DTCHEP!C352`, **không** dùng TNCT sau KT. Phần TNCT tăng thành thu nhập tính thuế × thuế suất kiểm tra.

Khóa từng năm gốc (`H32` = `[C3]` kê khai) mà để hàng năm sau (`H33:H36`) vẫn lấy full TNCT sau KT thì FIFO **nhảy cóc**: bỏ dư 2020 còn hạn, ăn lỗ 2021-2024. Sai luật và sai cả phương án khóa. Phải khóa **cả trần năm**.

Chế độ 2 là phương án kiểm tra. DN có thể yêu cầu chuyển thêm lỗ còn hạn. Nêu rõ khi bàn giao. Vụ Thanh Thanh Phương 15/12/2026: khóa 2025 = `175.291.146`; không khóa thì I26 trôi lên `221.340.566`.

Năm lỗ sau KT vẫn lỗ: chỉ giảm lỗ còn chuyển, không ra dòng thuế TNDN trên `TINH PHAT`. Tạm nộp thừa TNDN (`QHNS` G39 âm) tắt chậm nộp `K62`; **không** cấn được truy thu GTGT.

### E. Cộng phạt `6.500.000` trên `TINH PHAT`

Điều kiện: có ít nhất một năm trong kỳ vừa loại chi phí, vừa còn lỗ sau chuyển (cột thuế TNDN năm đó = 0).

1. Giữ nguyên công thức phạt 20% `N = ROUND((B+C)*20%, 0)` của năm có thiếu thuế. Không ghi `6.500.000` đè lên ô đó.
2. Cộng `6.500.000` vào **tổng tiền phạt** (cột tổng phạt / tổng phạt và truy thu), ghi chú *"Phạt thủ tục khai sai không làm thiếu thuế (còn lỗ sau chuyển lỗ)"*.
3. Năm vừa có giảm lỗ vừa có thiếu thuế: năm thiếu thuế giữ 20%; khoản `6.500.000` vẫn cộng thêm một lần cho các năm còn lỗ.
4. Hết thời hiệu phạt tiền (năm thứ 6-10): không cộng `6.500.000`; chuyển QĐ buộc khắc phục hậu quả theo `xu-phat-vphc-thue-hoa-don`.

## Bẫy

- Tin cột `[6]` XML còn chuyển kỳ sau trong khi năm gốc đã hết 5 năm.
- Zero năm trước kỳ khi user chưa xác nhận đã giảm hết lỗ.
- FIFO không khóa: tăng TNCT năm lãi bị lỗ còn hạn nuốt hết, không ra thuế.
- Khóa nửa vời: khóa năm gốc đang chuyển, để năm sau lấy full TNCT sau KT (I26 lệch, nhảy cóc FIFO).
- Coi giảm chi phí năm lỗ là truy thu TNDN.
- Máy móc phạt 20% trên năm còn lỗ sau chuyển. Đúng là cộng `6.500.000`, không 20%.
- Ghi `6.500.000` đè lên ô công thức 20% của năm có thiếu thuế.
- Bơm số gộp QLDN/BH/CPTC (không có hóa đơn, NKC, bảng kê) để tạo thuế hoặc khớp mốc 10tr. User chốt: nội dung loại phải cụ thể; truy thu dao động theo chứng từ.
- Phạt `6.500.000` vì tờ khai gốc còn dư lỗ sau khi đã chuyển hết `min(TNCT, lỗ còn hạn)`.
- Cộng tạm nộp thừa TNDN vào phương án GTGT.
- Ghi `CHUYEN LO` rồi đọc ngay `data_only` chưa `CalculateFull`.
- Index hàng/cột cứng khi phôi `Bang tinh` lệch hàng so với vụ mẫu.
- Đọc năm trên `KQKDSXKD` quét hết hàng header, cột phụ bên phải (vd cột 38 cũng ghi 2022) đè cột năm thật; chỉ lấy khối số tuyệt đối trước cột "Dọc - Ngang".

## Kiểm chứng

- Tổng `[C3]` các năm lãi trong kỳ = số đã chuyển trên `CHUYEN LO`.
- Năm hết hạn: phần dư = 0 đi tiếp; không còn trong "còn chuyển từ năm sau kỳ".
- Năm lỗ sau KT: `TINH PHAT` không có thuế TNDN năm đó; cột giảm lỗ trên `CHUYEN LO` khớp cột `E` `DTCHEP`.
- Chế độ 1: số chuyển năm lãi = min(TNCT sau KT, lỗ còn hạn FIFO).
- Chế độ 2: số chuyển năm lãi = `[C3]` kê khai; `I26` (hoặc ô tổng chuyển năm lãi) khớp `C352`, không khớp `D351`.
- Năm còn lỗ sau KT: thuế TNDN = 0, không có 20% năm đó; tổng phạt có thêm đúng một lần `6.500.000` nếu đã loại chi phí.
- Công thức 20% năm thiếu thuế còn nguyên, chưa bị ghi đè.
- Có file backup `_before_chuyenlo_` trong `0. BIEN BAN\`.

## Nối skill

1. `nhap-bang-tinh-tu-bao-cao-hdkd` - điền `KQKDSXKD` từ 03/TNDN.
2. **`chuyen-lo-tndn`** (skill này) - PL 03-2A, `CHUYEN LO`, khóa `[C3]` nếu user chốt.
3. `dien-bien-ban-tu-bang-tinh` - năm giảm lỗ thêm dòng `Giảm lỗ: ... đồng.` trên BBKT.
4. `cap-nhat-so-tu-tinh-phat-cham-nop` - đồng bộ tổng phạt (gồm `6.500.000` nếu có) lên sổ.
5. `xu-phat-vphc-thue-hoa-don` - Điều 16 NĐ 125 / NĐ 310: 20% khi thiếu thuế, cố định 6,5tr khi không thiếu thuế.

## Lịch sử (tự học)

- [2026-12-14] Vụ Thanh Thanh Phương MST 3600840461: 2020-2024 lỗ, 2025 lãi `175.291.146` đã chuyển hết từ lỗ 2020; dư 2020 `168.851.507` hết hạn sau 2025; 2021-2024 còn chuyển `796.844.746`. User chốt 2017-2019 đã giảm hết lỗ, đưa `C8:C10` về 0.
- [2026-12-15] Đổ thử PA2: khóa `D352=C352` nhưng FIFO `H33:H36` còn lấy full TNCT 2025 nên I26 = `221.340.566`. Sửa trần FIFO năm 2025 = `DTCHEP!C352` thì I26 = `175.291.146`.
- [2026-12-15] User chốt: chuyển lỗ mà không hết (năm còn lỗ sau loại chi phí) thì cộng thêm phạt cố định `6.500.000`, không lấy 20% năm đó. Vụ mẫu Phát Hoàng Long: phạt thủ tục `6.500.000` cộng với phạt 20%.
- [2026-12-15] Thanh Thanh Phương: chi phí loại phải gắn chứng từ cụ thể, không plug số gộp để neo 10tr. Gỡ plug 2021 `357.850.712` và 2022 `168.239.715`; FIFO lỗ 2020 nuốt TNCT 2021/2023/2025 → thuế 0, cộng đúng một lần `6.500.000` trên `N68` (công thức 20% năm giữ nguyên).
