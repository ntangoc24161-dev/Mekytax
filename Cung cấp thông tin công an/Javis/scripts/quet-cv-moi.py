# -*- coding: utf-8 -*-
"""Cửa kiểm CV MOI lúc 12h - tiết kiệm token.

Chạy trên VPS: liệt kê Drive qua hub MCP (Composio), không đụng LLM.
- Không có file mới / thư mục trống PDF-ảnh → in [SILENT] (im, không báo chat).
- Có file mới → in danh sách + tạo nhắc mode=task chạy ngay để phân loại/workflow.
"""
from __future__ import annotations

import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone, timedelta
from pathlib import Path

FOLDER_ID = "1CANEGTj5KR3M5biQBS_8YAr5lV4d70c6"
STATE = Path(__file__).resolve().parent / "quet-cv-moi.state.json"
BRAIN = "/brains/Cung cấp thông tin công an"
CHAT_ID = "web:mxo2pixj97tob30w"
HUB = os.environ.get("JAVIS_HUB", "http://127.0.0.1:7777")
TZ7 = timezone(timedelta(hours=7))

# Bỏ qua file theo dõi / tạm, không phải CV cần xử lý.
SKIP_PREFIX = ("~$",)
SKIP_EXT = {".xlsx", ".xls", ".csv", ".tmp", ".ds_store"}
DOC_EXT = {".pdf", ".doc", ".docx", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".heic"}

PROCESS_PROMPT = """Quét thư mục CV MOI. Phân loại TỪNG file theo checklist cứng rồi mới trigger.

CỬA KIỂM SỔ (BẮT BUỘC trước mọi bóc tách/ghi sổ, chốt 20/11/2026): nếu nghi Bao_cao_cong_van.xlsx đang mở thì chạy `python scripts/cua-kiem-dong-bao-cao.py` - nhắc bot CA @Kiem_soat_dieu_phoi_bot, best-effort đóng Excel trên máy đang chạy Javis, chờ Drive sync ~60s, rồi TỰ chạy tiếp (KHÔNG chờ chủ trả lời chat). VPS Docker thường không tắt được Excel trên máy Windows của chủ. Chỉ ghi đè đúng 1 file sống Drive fileId 1OWkt_HFG4Ew-i5Gf9FpXD71gPGsXmXph, không tạo bản dated mới.

NHÁNH B (CV trả lời đã ký) nếu có ≥1 dấu hiệu: (a) số hiệu ban hành dạng …/TCS3-KTr1|KTr2|KTr3; (b) tên file có TRA LOI / TRA_LOI / .signed / ky so / đã ký; (c) OCR: cơ quan ban hành là Thuế cơ sở/Thuế TP, kính gửi Công an, có chữ ký+mộc đỏ, trích yếu kiểu báo cáo kết quả xử lý theo CV… → trigger workflow theo-doi-cv-tra-loi-da-ky (Đang xử lý → Đã hoàn thành). Ưu tiên xử lý đúng file vừa thấy trong CV MOI.

NHÁNH A (CV Công an mới) nếu: cơ quan ban hành là Công an/CQCSĐT/CQANĐT/CSKT/ANĐT (hoặc số hiệu …/CSKT-…, …/ANĐT-…, …/YC-… từ CA) VÀ nội dung yêu cầu cung cấp hồ sơ/tài liệu/thông tin NNT → trigger workflow quản-lý-công-văn-công-an chỉ 2 bước bóc tách → phân công (KT1 in / KT2-KT3 Zalo, bắt buộc xem trước rồi chốt; sau bàn giao cập nhật cột O Đang xử lý). DỪNG sau phân công - không tự soạn thảo.

KHÔNG CHẮC nhánh nào → báo chat kèm tên file + lý do, không tự chọn, không ghi Đã hoàn thành.
CV MOI trống → trả lời đúng [SILENT].

FILE MỚI CẦN XỬ LÝ NGAY (do cửa kiểm script phát hiện):
{files}
"""


def _hub_token() -> str:
    for p in (
        Path(os.environ.get("JAVIS_STATE_DIR", "/data/state")) / ".hub_token",
        Path("/data/state/.hub_token"),
    ):
        if p.is_file():
            return p.read_text(encoding="utf-8").strip()
    raise RuntimeError("Không thấy hub token tại /data/state/.hub_token")


def _http_json(method: str, url: str, body: dict | None = None, headers: dict | None = None) -> dict:
    data = None if body is None else json.dumps(body).encode("utf-8")
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Content-Type", "application/json")
    for k, v in (headers or {}).items():
        req.add_header(k, v)
    try:
        with urllib.request.urlopen(req, timeout=90) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"HTTP {e.code} {url}: {raw[:500]}") from e
    return json.loads(raw) if raw else {}


def _list_cv_moi(token: str) -> list[dict]:
    payload = {
        "jsonrpc": "2.0",
        "id": 1,
        "method": "tools/call",
        "params": {
            "name": "composio__COMPOSIO_MULTI_EXECUTE_TOOL",
            "arguments": {
                "sync_response_to_workbench": False,
                "tools": [
                    {
                        "account": "googledrive_ralph-urbane",
                        "tool_slug": "GOOGLEDRIVE_FIND_FILE",
                        "arguments": {
                            "q": f"'{FOLDER_ID}' in parents and trashed = false",
                            "pageSize": 100,
                            "fields": "files(id,name,modifiedTime),nextPageToken",
                        },
                    }
                ],
            },
        },
    }
    headers = {
        "Authorization": f"Bearer {token}",
        "X-Javis-Mode": "full",
        "X-Javis-Engine": "script",
        # Header HTTP chỉ latin-1: percent-encode đường dẫn vault có dấu tiếng Việt.
        "X-Javis-Vault": urllib.parse.quote(BRAIN, safe="/"),
    }
    out = _http_json("POST", f"{HUB}/hub/mcp", payload, headers)
    text = ""
    for block in (out.get("result") or {}).get("content") or []:
        if isinstance(block, dict) and block.get("type") == "text":
            text += block.get("text") or ""
    if not text:
        raise RuntimeError(f"Hub không trả danh sách CV MOI: {json.dumps(out, ensure_ascii=False)[:600]}")
    data = json.loads(text)
    if not data.get("successful"):
        raise RuntimeError(f"Composio lỗi: {text[:600]}")
    files = []
    for item in ((data.get("data") or {}).get("results") or []):
        resp = (item.get("response") or {})
        if not resp.get("successful"):
            raise RuntimeError(f"GOOGLEDRIVE_FIND_FILE lỗi: {json.dumps(resp, ensure_ascii=False)[:600]}")
        files.extend(((resp.get("data") or {}).get("files")) or [])
    return files


def _is_doc(name: str) -> bool:
    low = name.lower()
    if any(low.startswith(p.lower()) for p in SKIP_PREFIX):
        return False
    ext = Path(low).suffix
    if ext in SKIP_EXT:
        return False
    if ext in DOC_EXT:
        return True
    # Không đuôi rõ: vẫn coi là tài liệu nếu không phải excel theo dõi
    return ext == "" or ext not in {".ini", ".lnk"}


def _load_seen() -> set[str]:
    if not STATE.exists():
        return set()
    try:
        return set(json.loads(STATE.read_text(encoding="utf-8")).get("seen", []))
    except Exception:
        return set()


def _save_seen(names: list[str]) -> None:
    STATE.write_text(
        json.dumps(
            {
                "seen": names,
                "scanned_at": datetime.now(TZ7).isoformat(timespec="seconds"),
            },
            ensure_ascii=False,
            indent=1,
        ),
        encoding="utf-8",
    )


def _queue_process(new_names: list[str]) -> str:
    """Tạo nhắc mode=task chạy ngay (localhost miễn auth) để AI chỉ chạy khi có file mới."""
    files_block = "\n".join(f"- {n}" for n in new_names)
    body = {
        "brain": BRAIN,
        "text": PROCESS_PROMPT.format(files=files_block),
        "label": f"Xử lý {len(new_names)} CV MOI mới",
        "mode": "task",
        "delay_min": 0,
        "chat_id": CHAT_ID,
        "muc_quyen": "full",
        "created_by": "quet-cv-moi.py",
        "allow_no_channel": True,
    }
    out = _http_json("POST", f"{HUB}/reminders", body)
    if not out.get("ok"):
        raise RuntimeError(f"Không tạo được việc xử lý: {json.dumps(out, ensure_ascii=False)[:500]}")
    return str(out.get("id") or "")


def main() -> int:
    try:
        token = _hub_token()
        files = _list_cv_moi(token)
    except Exception as e:
        print(f"Lỗi cửa kiểm CV MOI: {e}", file=sys.stderr)
        return 1

    docs = sorted(
        (f for f in files if _is_doc(str(f.get("name") or ""))),
        key=lambda f: str(f.get("name") or ""),
    )
    names = [str(f.get("name") or "") for f in docs]
    seen = _load_seen()
    new = [n for n in names if n not in seen]
    _save_seen(names)

    if not new:
        print("[SILENT]")
        return 0

    print(f"CV MOI có {len(new)} file mới:")
    for n in new:
        print(f"- {n}")
    try:
        rid = _queue_process(new)
        print(f"Đã kích việc xử lý {rid} (phân loại + workflow).")
    except Exception as e:
        print(f"Đã phát hiện file mới nhưng chưa kích được việc xử lý: {e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
