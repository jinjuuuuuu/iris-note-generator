# -*- coding: utf-8 -*-
"""
연구노트 생성기 - 드래그 앤 드롭 화면 (로컬 실행)

- 이 컴퓨터의 127.0.0.1에서만 열립니다. 회의록은 외부 서버로 전송되지 않습니다.
- 실행: python app.py  (브라우저가 자동으로 열립니다)
- 회의록 처리는 make_notes.py를 그대로 사용합니다.
"""
import csv
import json
import sys
import tempfile
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

import make_notes as mn

BASE = Path(__file__).resolve().parent
OUT_DIR = BASE / "연구노트_출력"
WEB_DIR = BASE / "web"
HOST = "127.0.0.1"
PORT = 8765
ALLOWED = {".hwp", ".hwpx", ".pdf", ".docx", ".txt"}

LOCK = threading.Lock()
ENTRIES = []  # 업로드된 회의록: 성공(title/head/lines) 또는 실패(error)
NEXT_ID = [1]


def safe_upload_name(name):
    import re
    base = Path(name).name or "upload"
    return re.sub(r'[\\/:*?"<>|]', "_", base)[:120]


def parse_upload(name, data):
    ext = Path(name).suffix.lower()
    if ext not in ALLOWED:
        raise ValueError(f"지원하지 않는 형식입니다: {ext or '(확장자 없음)'}")
    tmp = Path(tempfile.mkdtemp(prefix="upload_"))
    try:
        path = tmp / safe_upload_name(name)
        path.write_bytes(data)
        lines = mn.read_lines(path)
        if not lines:
            raise ValueError("본문을 읽지 못했습니다(빈 파일이거나 이미지 기반 PDF).")
        return {
            "title": mn.pick_title(lines, Path(name)),
            "head": mn.extract_header(lines),
            "lines": lines,
        }
    finally:
        for f in tmp.glob("*"):
            f.unlink(missing_ok=True)
        tmp.rmdir()


def note_for(e, cfg, projects):
    return mn.make_note(e["title"], e["head"], e["lines"], cfg, projects, e.get("choice", "auto"),
                        mn.parse_supplement_text(e.get("supplement_text", "")))


def state_payload():
    cfg = mn.load_config()
    projects = mn.load_projects()["items"]
    notes = []
    for e in list(ENTRIES):
        if "error" in e:
            notes.append({"id": e["id"], "name": e["name"], "error": e["error"]})
            continue
        d = note_for(e, cfg, projects)
        notes.append({
            "id": e["id"],
            "name": e["name"],
            "title": e["title"],
            "date": e["head"]["일시"],
            "unset": d["unset"],
            "choice": e.get("choice", "auto"),
            "project_id": d["project"]["id"] if d["project"] else "",
            "project_name": d["project"]["name"] if d["project"] else "",
            "match_status": d["match"]["status"],
            "match_reason": d["match"]["reason"],
            "members": [m["name"] for m in d["members"]],
            "nonmembers": [f"{p['org']} {p['name']}" for p in d["nonmembers"]],
            "people_count": d["people_count"],
            "supplement_text": e.get("supplement_text", ""),
            "supplement_count": len(d["supplement"]),
            "count_note": d["count_note"],
            "text": mn.preview_text(d),
        })
    return {"config": cfg, "projects": projects, "notes": notes, "outdir": str(OUT_DIR)}


def export_notes(make_pdf=False):
    cfg = mn.load_config()
    projects = mn.load_projects()["items"]
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    # 이전 실행의 결과물(노트 .docx/.pdf, index.csv)만 지운다. 다른 파일은 건드리지 않는다.
    for pattern in ("*.docx", "*.pdf"):
        for old in OUT_DIR.glob(pattern):
            old.unlink()
    rows = []
    count = 0
    check = 0
    for i, e in enumerate(list(ENTRIES), 1):
        if "error" in e:
            rows.append([i, e["name"]] + [""] * (len(mn.INDEX_HEADER) - 3) + [f"실패: {e['error']}"])
            continue
        d = note_for(e, cfg, projects)
        fname = f"{i:02d}_{mn.safe_name(d['title'])}.docx"
        mn.build_docx(OUT_DIR / fname, d)
        note = ""
        if make_pdf:
            try:
                mn.docx_to_pdf(OUT_DIR / fname)
            except Exception as ex:
                note = f"PDF 실패: {ex}"
        rows.append(mn.index_row(i, e["name"], d, fname, note))
        count += 1
        if d["match"]["status"] == "확인 필요":
            check += 1
    with open(OUT_DIR / "index.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(mn.INDEX_HEADER)
        w.writerows(rows)
    return {"dir": str(OUT_DIR), "count": count, "check": check}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def _send(self, code, body, ctype):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                   "application/json; charset=utf-8")

    def _body(self):
        n = int(self.headers.get("Content-Length", 0) or 0)
        return self.rfile.read(n) if n else b""

    def do_GET(self):
        u = urlparse(self.path)
        if u.path == "/":
            self._send(200, (WEB_DIR / "index.html").read_bytes(), "text/html; charset=utf-8")
        elif u.path == "/api/state":
            with LOCK:
                self._json(state_payload())
        else:
            self._json({"error": "not found"}, 404)

    def do_POST(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        body = self._body()
        if u.path == "/api/upload":
            name = unquote(q.get("name", [""])[0])
            try:
                parsed = parse_upload(name, body)
                with LOCK:
                    ENTRIES.append({"id": NEXT_ID[0], "name": name, "supplement_text": "", "choice": "auto",
                                    **parsed})
                    NEXT_ID[0] += 1
            except Exception as ex:
                with LOCK:
                    ENTRIES.append({"id": NEXT_ID[0], "name": name, "error": str(ex)})
                    NEXT_ID[0] += 1
            with LOCK:
                self._json(state_payload())
        elif u.path == "/api/config":
            new = json.loads(body.decode("utf-8") or "{}")
            cfg = dict(mn.DEFAULT_CONFIG)
            for k in mn.DEFAULT_CONFIG:
                if k in new:
                    cfg[k] = str(new[k]).strip() or mn.UNSET
            mn.CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
            with LOCK:
                self._json(state_payload())
        elif u.path == "/api/project":
            new = json.loads(body.decode("utf-8") or "{}")
            name = str(new.get("name", "")).strip()
            if not name:
                self._json({"error": "과제명을 입력하세요."}, 400)
                return
            data = mn.load_projects()
            pid = new.get("id") or mn.new_project_id()
            item = {"id": pid, "name": name,
                    "members": mn.parse_members(str(new.get("members_text", ""))),
                    "keywords": str(new.get("keywords", "")).strip()}
            idx = next((i for i, p in enumerate(data["items"]) if p["id"] == pid), None)
            if idx is None:
                data["items"].append(item)
            else:
                data["items"][idx] = item  # 목록 순서를 유지한다
            mn.save_projects(data)
            with LOCK:
                payload = state_payload()
                payload["saved_id"] = pid
                self._json(payload)
        elif u.path == "/api/project/delete":
            pid = q.get("id", [""])[0]
            data = mn.load_projects()
            data["items"] = [p for p in data["items"] if p["id"] != pid]
            mn.save_projects(data)
            with LOCK:
                for e in ENTRIES:
                    if e.get("choice") == pid:
                        e["choice"] = "auto"
                self._json(state_payload())
        elif u.path == "/api/assign":
            nid = int(q.get("id", ["0"])[0])
            choice = q.get("pid", ["auto"])[0] or "auto"
            with LOCK:
                for e in ENTRIES:
                    if e["id"] == nid:
                        e["choice"] = choice
                self._json(state_payload())
        elif u.path == "/api/remove":
            nid = int(q.get("id", ["0"])[0])
            with LOCK:
                ENTRIES[:] = [e for e in ENTRIES if e["id"] != nid]
                self._json(state_payload())
        elif u.path == "/api/clear":
            with LOCK:
                ENTRIES.clear()
                self._json(state_payload())
        elif u.path == "/api/supplement":
            nid = int(q.get("id", ["0"])[0])
            text = str(json.loads(body.decode("utf-8") or "{}").get("text", ""))
            with LOCK:
                for e in ENTRIES:
                    if e["id"] == nid:
                        e["supplement_text"] = text
                self._json(state_payload())
        elif u.path == "/api/export":
            make_pdf = bool(json.loads(body.decode("utf-8") or "{}").get("pdf", False))
            with LOCK:
                self._json(export_notes(make_pdf))
        else:
            self._json({"error": "not found"}, 404)


class ExclusiveServer(ThreadingHTTPServer):
    """같은 포트에 서버가 두 개 뜨지 않게 한다.
    Windows에서 기본값(allow_reuse_address)은 이미 쓰는 포트에도 다시 열려서, 예전 서버가 요청을 받는 일이 생겼다."""
    allow_reuse_address = False

    def server_bind(self):
        import socket
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def main():
    if sys.platform == "win32":
        sys.stdout.reconfigure(encoding="utf-8")
    port = PORT
    if "--port" in sys.argv:
        port = int(sys.argv[sys.argv.index("--port") + 1])
    try:
        server = ExclusiveServer((HOST, port), Handler)
    except OSError:
        print(f"연구노트 생성기가 이미 실행 중입니다 (http://{HOST}:{port}).")
        print("새로 시작하려면 먼저 열려 있는 연구노트 생성기 창을 모두 닫고 start.bat을 다시 실행하세요.")
        return
    url = f"http://{HOST}:{port}"
    print(f"연구노트 생성기 실행 중: {url}")
    print("종료하려면 이 창에서 Ctrl+C를 누르세요.")
    if "--no-browser" not in sys.argv:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("종료합니다.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
