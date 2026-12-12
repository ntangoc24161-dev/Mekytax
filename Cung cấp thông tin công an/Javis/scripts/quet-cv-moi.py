# -*- coding: utf-8 -*-
"""Quét thư mục CV MOI, chỉ báo file CHƯA TỪNG thấy. Không đọc, không phân loại, không ghi sổ.

Không có file mới thì in ra không gì cả, nên Telegram không nhận tin. Có file mới thì in danh
sách để chủ tự nhắn lại Javis xử lý. Trạng thái các file đã thấy nằm cạnh script này.
"""
import json
import sys
from pathlib import Path

FOLDER = Path(r"I:\My Drive\HS CONG AN-2025-2026\HS CUNG CAP CA 2026"
              r"\1. CUNG CAP CONG AN NAM 2026\0. CV MOI")
STATE = Path(__file__).resolve().parent / "quet-cv-moi.state.json"


def main() -> int:
    if not FOLDER.is_dir():
        print("Không thấy thư mục CV MOI trên ổ I:. Kiểm tra Google Drive đã kết nối chưa.",
              file=sys.stderr)
        return 1
    seen = set()
    if STATE.exists():
        try:
            seen = set(json.loads(STATE.read_text(encoding="utf-8")).get("seen", []))
        except Exception:
            seen = set()
    current = sorted(p.name for p in FOLDER.iterdir()
                     if p.is_file() and p.name.lower() != "desktop.ini")
    new = [n for n in current if n not in seen]
    STATE.write_text(json.dumps({"seen": current}, ensure_ascii=False, indent=1), encoding="utf-8")
    if new:
        print("CV MOI có " + str(len(new)) + " file mới chưa xử lý:")
        for n in new:
            print("- " + n)
        print("Nhắn lại Javis để phân loại và xử lý.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
