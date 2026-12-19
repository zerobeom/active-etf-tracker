"""
Active ETF Tracker — PC 프로그램 실행 파일.

실행하면 내 컴퓨터 안에서만 쓰는 작은 웹서버가 켜지고, 기본 브라우저에 화면이 열린다.
검은 창(이 프로그램)을 닫으면 종료된다.
"""
import json
import os
import socket
import subprocess
import sys
import threading
import traceback
import webbrowser
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
from urllib.parse import unquote, urlparse

import core

APP_VERSION = "1.1.0"
PORT_CANDIDATES = [8765, 8766, 8767, 8768, 0]


def web_dir() -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / "web"


IMPORT_STATE = {"running": False, "msg": ""}


class Handler(SimpleHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass   # 접속 기록은 안 찍음(검은 창이 지저분해짐)

    # ── 파일 제공: 화면(web 폴더) + 데이터(문서\ActiveETF\data) ──
    def translate_path(self, path):
        p = unquote(urlparse(path).path)
        if p.startswith("/data/"):
            rel = p[len("/data/"):]
            target = (core.DATA / rel).resolve()
            if core.DATA.resolve() in target.parents or target == core.DATA.resolve():
                return str(target)
            return str(core.DATA / "__forbidden__")
        if p in ("", "/"):
            p = "/index.html"
        target = (web_dir() / p.lstrip("/")).resolve()
        if web_dir().resolve() in target.parents:
            return str(target)
        return str(web_dir() / "__forbidden__")

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(n) if n else b""

    def do_GET(self):
        if self.path.startswith("/api/scan"):
            return self._json(core.scan_new_files())
        if self.path.startswith("/api/status"):
            st = core.status()
            st["version"] = APP_VERSION
            st["import"] = IMPORT_STATE
            return self._json(st)
        return super().do_GET()

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            if path == "/api/preview":
                fn = unquote(self.headers.get("X-Filename") or "")
                slug = self.headers.get("X-Slug") or None
                d = self.headers.get("X-Date") or None
                data = self._body()
                print(f"[올리기] {fn}")
                return self._json(core.preview(data, fn, slug=slug, date_iso=d))
            if path == "/api/preview-path":
                req = json.loads(self._body() or b"{}")
                p = core.source_path(req["rel"])
                print(f"[읽기] {req['rel']}")
                return self._json(core.preview(p.read_bytes(), p.name, slug=req.get("slug") or None,
                                               date_iso=req.get("date") or None))
            if path == "/api/skip-file":
                req = json.loads(self._body() or b"{}")
                core.mark_imported(req["rel"], "skipped")
                return self._json({"ok": True})
            if path == "/api/open-source":
                open_folder(core.SOURCE_DIR)
                return self._json({"ok": True})
            if path == "/api/save":
                req = json.loads(self._body() or b"{}")
                r = core.save(req["token"], req["slug"], req["date"], req.get("tickers") or {})
                if req.get("rel"):
                    core.mark_imported(req["rel"], "saved", r["slug"], r["date"])
                print(f"[저장] {core.BY_SLUG[r['slug']]['name']} · {r['date']}")
                return self._json(r)
            if path == "/api/backup":
                r = core.backup()
                print(f"[백업] {r['path']}")
                return self._json(r)
            if path == "/api/open-folder":
                open_folder(core.APP_DIR)
                return self._json({"ok": True, "path": str(core.APP_DIR)})
            if path == "/api/import":
                if not IMPORT_STATE["running"]:
                    threading.Thread(target=run_import, daemon=True).start()
                return self._json({"ok": True})
            if path == "/api/refresh-perf":
                threading.Thread(target=core.refresh_all_perf, daemon=True).start()
                return self._json({"ok": True})
            return self._json({"ok": False, "error": "unknown"}, 404)
        except Exception as e:
            traceback.print_exc()
            return self._json({"ok": False, "error": str(e)}, 200)


def run_import():
    IMPORT_STATE.update(running=True, msg="GitHub에서 기존 기록을 내려받는 중… (1~3분)")
    try:
        def prog(m):
            print("[가져오기]", m)
            IMPORT_STATE["msg"] = m
        r = core.import_from_github(prog)
        IMPORT_STATE["msg"] = f"완료: {r['added']}개 파일을 가져왔어요."
        core.refresh_all_perf()
    except Exception as e:
        IMPORT_STATE["msg"] = f"실패: {e}"
        print("[가져오기] 실패:", e)
    finally:
        IMPORT_STATE["running"] = False


def open_folder(p: Path):
    p.mkdir(parents=True, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(str(p))   # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(p)])
    else:
        subprocess.Popen(["xdg-open", str(p)])


def make_server():
    for port in PORT_CANDIDATES:
        try:
            return ThreadingHTTPServer(("127.0.0.1", port), Handler)
        except OSError:
            continue
    raise RuntimeError("사용할 수 있는 포트를 찾지 못했어요.")


def already_running(port=8765):
    """이 프로그램이 이미 켜져 있는지(같은 주소에서 /api/status가 응답하는지) 확인."""
    import urllib.request
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/status", timeout=1) as r:
            return b"data_dir" in r.read()
    except Exception:
        return False


def main():
    if already_running():
        print("이미 실행 중이에요. 브라우저 화면을 다시 열게요.")
        webbrowser.open("http://127.0.0.1:8765/")
        return
    core.ensure_dirs()
    srv = make_server()
    url = f"http://127.0.0.1:{srv.server_address[1]}/"
    print("=" * 60)
    print(f" Active ETF Tracker (PC) v{APP_VERSION}")
    print(f" 화면 주소 : {url}")
    print(f" 기준 폴더  : {core.BASE_DIR}")
    print(f" 엑셀 폴더  : {core.SOURCE_DIR}")
    print(f" 기록 폴더  : {core.APP_DIR}")
    print(" 이 검은 창을 닫으면 프로그램이 종료돼요.")
    print("=" * 60)
    if "--no-browser" not in sys.argv:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
