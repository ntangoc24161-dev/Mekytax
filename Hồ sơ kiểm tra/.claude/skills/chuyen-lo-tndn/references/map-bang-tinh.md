# Bản đồ ô chuyển lỗ trên Bảng tính

Phôi `Bang tinh.xlsx` vụ Thanh Thanh Phương (đọc 14-15/12/2026). Trước khi ghi vụ khác, đọc header hàng thật. Không copy index này như hằng số.

## DTCHEP (năm lãi, khối 2025)

| Ô | Ý nghĩa |
| :--- | :--- |
| `C351` | TNCT kê khai `[C1]` |
| `D351` | TNCT sau kiểm tra |
| `C352` | Chuyển lỗ kê khai `[C3]` |
| `D352` | Chuyển lỗ sau kiểm tra. Chế độ 2: `='=C352'` |
| `D353` | Thu nhập tính thuế sau chuyển lỗ |
| `D354` | Thuế suất kiểm tra (vụ này 0,17) |
| `E355` | Thuế TNDN sau kiểm tra, trỏ sang `TINH PHAT` |

## CHUYEN LO

| Vùng | Ý nghĩa |
| :--- | :--- |
| Hàng 8-10 | Năm trước kỳ (2017-2019). User chốt đã giảm hết thì `C8:C10` = 0 |
| Hàng 11-16 / 21-27 | Năm trong kỳ. Cột G = số giảm lỗ qua KT |
| `H32` | FIFO chuyển lỗ năm gốc đang bù năm lãi (vd 2020 vào 2025) |
| `H33:H36` | FIFO các năm gốc sau. Không để lấy full TNCT sau KT khi đang khóa `[C3]` |
| `I26` | Tổng đã chuyển năm lãi sau KT. Chế độ 2 phải = `C352` |
| `J32` | Phần hết hạn của năm gốc (vd dư 2020 sau 2025) |
| `K37` | Lỗ còn chuyển từ năm sau kỳ |

Công thức khóa trần năm lãi (chế độ 2): thu nhập FIFO năm đó = `MIN(<ô TNCT FIFO>, DTCHEP!C352)`, áp cho **mọi hàng năm gốc** của đúng năm lãi, không chỉ hàng năm đang bù.

## TINH PHAT + QHNS

| Ô | Ý nghĩa |
| :--- | :--- |
| `B62` | Truy thu TNDN năm lãi, `=DTCHEP!E355` (hoặc `E235` năm khác) |
| `N62` | Phạt 20% trên thuế thiếu. Không ghi đè `6.500.000` vào ô này |
| `K62` | Chậm nộp. Nếu `QHNS!G39 < 0` (tạm nộp thừa) thì `K62 = 0` |
| Tổng phạt | Cộng thêm `6.500.000` khi có năm còn lỗ sau chuyển (phạt thủ tục), tách khỏi cột 20% |
| `QHNS!G39` | Nghĩa vụ TNDN sau bù trừ tạm nộp |

Tạm nộp thừa TNDN không cấn truy thu GTGT. Phạt cố định `6.500.000` cộng thêm vào tổng phạt, không nhét vào công thức 20%.
