#!/usr/bin/env python3
"""Cầu nối TTTOS -> Meky Office. Chỉ dùng thư viện chuẩn. Không có lệnh xóa."""
import json, os, sys, argparse, urllib.request, urllib.parse, urllib.error, http.cookiejar

CFG = os.environ.get("MEKY_CFG", "/data/state/meky-office.json")
MIME = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
}

def main():
    p = argparse.ArgumentParser()
    s = p.add_subparsers(dest="cmd", required=True)
    s.add_parser("list").add_argument("--q", default="")
    d = s.add_parser("download"); d.add_argument("id", type=int); d.add_argument("path")
    u = s.add_parser("upload"); u.add_argument("path"); u.add_argument("--title")
    m = s.add_parser("update"); m.add_argument("id", type=int); m.add_argument("path")
    a = p.parse_args()
    c = json.load(open(CFG, encoding="utf-8"))
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))

    def call(method, path, body=None, ctype="application/json", raw=False):
        if isinstance(body, dict):
            body = json.dumps(body).encode()
        r = urllib.request.Request(c["url"] + path, data=body, method=method)
        if body is not None:
            r.add_header("Content-Type", ctype)
        try:
            with op.open(r, timeout=120) as f:
                data = f.read()
        except urllib.error.HTTPError as e:
            sys.exit(f"Lỗi {e.code}: {e.read().decode('utf-8', 'replace')[:300]}")
        return data if raw else json.loads(data or b"{}")

    def read(path):
        ext = os.path.splitext(path)[1].lower()
        if ext not in MIME:
            sys.exit("Chỉ nhận .docx, .xlsx, .pptx")
        return ext, open(path, "rb").read()

    call("POST", "/api/login", {"username": c["username"], "password": c["password"]})
    try:
        if a.cmd == "list":
            for x in call("GET", "/api/documents?q=" + urllib.parse.quote(a.q))["documents"]:
                print(f'{x["id"]}\t{x["ext"]}\tv{x["version"]}\t{x["level"]}\t{x["owner"]}\t{x["title"]}')
        elif a.cmd == "download":
            if os.path.exists(a.path):
                sys.exit("File đích đã có, chọn tên khác")
            data = call("GET", f"/api/documents/{a.id}/file", raw=True)
            open(a.path, "xb").write(data)
            print("Đã tải về", a.path)
        elif a.cmd == "upload":
            ext, data = read(a.path)
            title = a.title or os.path.splitext(os.path.basename(a.path))[0]
            r = call("POST", "/api/documents?title=" + urllib.parse.quote(title), data, MIME[ext])
            call("POST", f'/api/documents/{r["id"]}/share', {"username": c["share_with"], "level": "edit"})
            print(f'Đã đưa lên: id {r["id"]}, "{r["title"]}", đã chia sẻ quyền sửa cho {c["share_with"]}')
        else:
            ext, data = read(a.path)
            doc = call("GET", f"/api/documents/{a.id}")["document"]
            if doc["ext"] != ext[1:]:
                sys.exit(f'Tài liệu là .{doc["ext"]}, file gửi lên là {ext}')
            call("POST", f"/api/documents/{a.id}/lock", {})
            try:
                r = call("PUT", f"/api/documents/{a.id}/file", data, MIME[ext])
            finally:
                call("DELETE", f"/api/documents/{a.id}/lock")
            print(f'Đã lưu phiên bản {r["version"]} (bản cũ còn trong lịch sử)')
    finally:
        call("POST", "/api/logout", {})

if __name__ == "__main__":
    main()
