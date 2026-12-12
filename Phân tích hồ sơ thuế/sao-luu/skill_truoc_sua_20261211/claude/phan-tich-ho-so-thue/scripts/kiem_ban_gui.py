"""Rà bản gửi công ty: tìm cụm từ nội bộ còn sót. Báo để người xem, không tự sửa.

    python kiem_ban_gui.py <tệp .xlsx>      (mã thoát 1 nếu có chỗ cần xem)
"""
import re
import sys

import openpyxl

MAU = {
    "danh sách cảnh báo": r"\bF0\b|\bF1\b|CVCBRR|cảnh báo|công an",
    "đánh giá nội bộ": r"rủi ro|khả năng cao|cần giải trình trước|chờ dữ liệu|truy thu|ấn định",
    "ghi chú làm việc": r"cán bộ|đã chốt|nội bộ|danh bạ|skill|\bKQ\d|ước tính|giả định",
    # chỉ dải số có thật của từng họ quy tắc; bỏ qua mã tài sản ghi sau chữ "mã" và mã hợp đồng
    "mã quy tắc": r"(?<!mã )\b(DQ0[1-8]|GT(0[1-9]|1[0-6])|TN(0[1-9]|1\d|2[0-2])|TT0[1-6]|HD0[1-9]|LD0[1-5]|LK0[1-2]|LS0[1-2]|KH0[1-7]|DT0[1-3]|TC(0[1-9]|1\d|2[0-8]))\b(?![/\-])",
}


def tim(wb):
    ra = []
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    for loai, mau in MAU.items():
                        m = re.search(mau, c.value, 0 if loai == "mã quy tắc" else re.I)
                        if m:
                            ra.append((ws.title, c.coordinate, loai, m[0], c.value[:100]))
    return ra


def main(argv):
    ra = tim(openpyxl.load_workbook(argv[0], data_only=True))
    for r in ra:
        print(" | ".join(r))
    print(f"Cần xem: {len(ra)} chỗ" if ra else "Không thấy cụm từ nội bộ. Vẫn phải đọc lại bằng mắt.")
    return 1 if ra else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv[1:]))
