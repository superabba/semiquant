# -*- coding: utf-8 -*-
"""엑셀을 저장하면 화면이 자동 갱신되는 검량선 뷰어. 이 PC 안(127.0.0.1)에서만 동작한다.
사용:  py viewer_server.py [엑셀파일] [--port 8765] [--no-browser] [--no-gui]"""
import argparse, json, os, re, secrets, subprocess, threading, time, urllib.parse, webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import build_viewer as bv
import importer

ap = argparse.ArgumentParser()
ap.add_argument("xlsx", nargs="?")
ap.add_argument("--port", type=int, default=8765)
ap.add_argument("--no-browser", action="store_true")
ap.add_argument("--no-gui", action="store_true")
args = ap.parse_args()

lock = threading.Lock()
BOOT = str(time.time_ns())  # 다시 실행하면 값이 달라져, 열려 있던 예전 화면도 새로고침된다
TOKEN = secrets.token_hex(16)  # 다른 웹페이지가 저장 요청을 보내지 못하게 하는 값
MAX_UPLOAD = 20 * 1024 * 1024
LAST = bv.HERE / "마지막_엑셀.txt"  # 마지막에 선택·저장한 엑셀 경로
IMPORT_TEMPLATE = bv.TEMPLATE.with_name("import_template.html")
previews = {}
import_lock = threading.Lock()


# 원본 이름, 또는 가져오기로 저장한 '원본이름_날짜_시각(_번호).xlsx'
VERSION_NAME = re.compile(re.escape(bv.SRC.stem) + r"(?:_(\d{8}_\d{6})(?:_(\d+))?)?\.(?:xlsx|xlsm)", re.IGNORECASE)


def latest_excel():
    """exe 폴더와 마지막으로 쓴 엑셀의 폴더에서, 파일 이름의 저장 시각이 가장 최근인 정량 엑셀.
    수정 시각은 쓰지 않는다(예전 파일을 열어 저장하면 최신처럼 보이기 때문). 없으면 None."""
    folders = [bv.HERE]
    try:
        last = Path(LAST.read_text(encoding="utf-8").strip())
        if last.parent.is_dir() and last.parent.resolve() != bv.HERE:  # 파일이 없어졌어도 그 폴더는 확인
            folders.append(last.parent)
    except OSError:
        pass
    found = []
    for folder in folders:
        try:
            for f in folder.iterdir():
                m = VERSION_NAME.fullmatch(f.name)  # Excel 잠금 파일(~$...)과 임시 파일은 제외된다
                if m and f.is_file():
                    found.append(((m.group(1) or "", int(m.group(2) or 1), folder == bv.HERE), f))
        except OSError:
            pass
    return max(found, key=lambda x: x[0])[1] if found else None


def initial_path():
    if args.xlsx:
        return Path(args.xlsx)
    return latest_excel() or bv.SRC


def startup_notice():
    """이름 규칙이 달라 자동 선택에서 빠진, 마지막으로 쓴 엑셀이 있으면 알린다."""
    if args.xlsx:
        return ""
    try:
        last = Path(LAST.read_text(encoding="utf-8").strip())
    except OSError:
        return ""
    if last.is_file() and not VERSION_NAME.fullmatch(last.name):
        return (f"✖ 마지막으로 사용한 '{last.name}'은 이름 규칙이 달라 자동으로 선택하지 않았습니다. "
                "지금 읽은 파일이 맞는지 확인하고, 다르면 [엑셀 파일 선택]으로 고르십시오.")
    return ""


NOTICE = startup_notice()


def newer_than_current():
    """지금 파일보다 최신인 저장본의 이름. 없으면 ''."""
    newest = None if args.xlsx else latest_excel()
    return newest.name if newest and newest.resolve() != state["path"].resolve() else ""


def use_excel(path):
    """읽을 엑셀을 바꾼다. 인자 없이 실행했을 때만 다음 실행을 위해 기억한다."""
    state["path"] = Path(path)
    if not args.xlsx:
        try:
            LAST.write_text(str(Path(path).resolve()), encoding="utf-8")
        except OSError:
            pass


state = dict(path=initial_path(), stamp=None, version=0, html=None, error=None)


def stamp_of(path):
    st = path.stat()
    return str(path.resolve()), st.st_mtime_ns, st.st_size


def do_preview(content, filename):
    path = state["path"]
    stamp = stamp_of(path)
    parsed = importer.parse(content)
    analysis = importer.analyze(parsed, bv.build(path))
    key = secrets.token_hex(8)
    previews.clear()
    newer = newer_than_current()
    previews[key] = dict(parsed=parsed, analysis=analysis, stamp=stamp, source=filename, newer=newer)
    return dict(id=key, source=filename, excel=str(path), newer=newer, **analysis)


def do_save(req):
    p = previews.get(req.get("id"))
    if p is None:
        raise ValueError("미리보기가 만료되었습니다. 파일을 다시 선택하십시오.")
    path = state["path"]
    if stamp_of(path) != p["stamp"]:
        raise ValueError("미리보기 이후 현재 엑셀이 바뀌었습니다. 파일을 다시 선택해 비교하십시오.")
    criterion = req.get("criterion")
    if criterion not in ("r2", "acc"):
        raise ValueError("선택 기준이 올바르지 않습니다.")
    if newer_than_current() and req.get("allowOld") is not True:
        raise ValueError(f"지금 파일은 최신 저장본이 아닙니다(최신: {newer_than_current()}). 이대로 저장하면 최신본의 변경이 "
                         "빠진 파일이 새 최신본이 됩니다. [엑셀 파일 선택]으로 최신 파일을 고르거나, 화면의 확인란을 체크하십시오.")
    out = importer.save(path, p["parsed"], p["analysis"], req.get("choices") or {}, criterion, p["source"],
                        keep_raw=req.get("keepRaw") is True, refs=req.get("refs"))
    previews.clear()
    use_excel(out)
    refresh()
    return dict(saved=str(out), previous=str(path))


def refresh():
    """엑셀이 바뀌었으면 다시 읽는다. 실패하면 직전 화면을 유지하고 다음에 재시도."""
    with lock:
        try:
            path = state["path"]
            stamp = (str(path),) + tuple((p.stat().st_mtime_ns, p.stat().st_size) for p in (path, bv.TEMPLATE))
            if stamp == state["stamp"]:
                state["error"] = None
                return
            data = bv.build(path)
            data["notice"] = NOTICE  # 최신본 여부는 화면이 /version으로 계속 확인한다
            html = bv.render(data, live=True)
            state.update(stamp=stamp, html=html, version=state["version"] + 1, error=None)
        except Exception as e:
            state["error"] = f"{type(e).__name__}: {e}"


def snapshot():
    """화면, 버전, 오류를 같은 시점의 값으로 함께 읽는다."""
    with lock:
        return state["html"], f"{BOOT}-{state['version']}", state["error"]


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def send(self, code, ctype, body):
        self.send_response(code)
        self.send_header("Content-Type", ctype + "; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        port = self.server.server_address[1]
        if self.headers.get("Host") not in (f"127.0.0.1:{port}", f"localhost:{port}"):
            return self.send(403, "text/plain", b"forbidden")
        if self.path == "/import":
            page = IMPORT_TEMPLATE.read_text(encoding="utf-8").replace("__TOKEN__", TOKEN)
            return self.send(200, "text/html", page.encode())
        if self.path not in ("/", "/version"):
            return self.send(404, "text/plain", b"not found")
        refresh()
        html, version, error = snapshot()
        if self.path == "/version":
            body = json.dumps(dict(version=version, error=error, newer=newer_than_current()))
            return self.send(200, "application/json", body.encode())
        if html is None:
            return self.send(500, "text/plain", f"엑셀을 읽지 못했습니다. {error}".encode())
        page = html.replace("/*__VERSION__*/0", json.dumps(version))
        self.send(200, "text/html", page.encode())

    def reply(self, code, obj):
        self.send(code, "application/json", json.dumps(obj, ensure_ascii=False).encode())

    def do_POST(self):
        port = self.server.server_address[1]
        if self.headers.get("Host") not in (f"127.0.0.1:{port}", f"localhost:{port}")                 or not secrets.compare_digest(self.headers.get("X-Token", ""), TOKEN):
            return self.reply(403, dict(error="화면이 만료되었습니다. 새로고침한 뒤 다시 시도하십시오."))
        try:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= MAX_UPLOAD:
                raise ValueError("파일이 비었거나 20MB보다 큽니다.")
            body = self.rfile.read(size)
            with import_lock:
                if self.path == "/api/preview":
                    name = urllib.parse.unquote(self.headers.get("X-File-Name", ""))
                    return self.reply(200, do_preview(body, name))
                if self.path == "/api/save":
                    return self.reply(200, do_save(json.loads(body)))
            self.reply(404, dict(error="not found"))
        except PermissionError as e:
            self.reply(400, dict(error=f"파일을 쓸 수 없습니다. 엑셀 폴더의 권한을 확인하십시오. ({e})"))
        except ValueError as e:
            self.reply(400, dict(error=str(e)))
        except Exception as e:
            self.reply(400, dict(error=f"{type(e).__name__}: {e}"))


class Server(ThreadingHTTPServer):
    allow_reuse_address = False  # Windows에서 같은 포트 중복 실행 방지
    daemon_threads = True

    def handle_error(self, request, client_address):
        pass  # 브라우저가 연결을 끊는 경우. 창 모드 exe에는 출력할 콘솔이 없다.


def find_modern_browser():
    """Chrome 또는 새 Edge의 실행 파일. 장비 PC의 기본 브라우저가 Internet Explorer인 경우가 있어 먼저 찾는다."""
    found = []
    try:
        import winreg
        for exe in ("chrome.exe", "msedge.exe"):
            for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                try:
                    value = winreg.QueryValue(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths" + "\\" + exe)
                    found.append(value.strip('"'))
                except OSError:
                    pass
    except ImportError:
        pass
    for root in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        base = os.environ.get(root)
        if base:
            found += [os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"),
                      os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe")]
    return next((p for p in found if p and os.path.isfile(p)), None)


def open_url(url):
    """Chrome·Edge로 열고, 없으면 기본 브라우저로 연다. 반환값: 사용한 Chrome·Edge 경로 또는 None."""
    path = find_modern_browser()
    if path:
        try:
            subprocess.Popen([path, url])
            return path
        except OSError:
            pass
    webbrowser.open(url)
    return None


def window(url):
    """작은 조작 창. 창을 닫으면 프로그램이 종료된다."""
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.title("검량선 뷰어")
    root.resizable(False, False)
    info = tk.Label(root, justify="left", anchor="w", wraplength=440, width=62, height=9)
    info.pack(padx=14, pady=(12, 6))

    def choose():
        name = filedialog.askopenfilename(parent=root, title="정량에 사용할 엑셀 선택",
                                          initialdir=str(state["path"].parent),
                                          filetypes=[("Excel 파일", "*.xlsx *.xlsm")])
        if name:
            use_excel(name)
            refresh()

    browser = {"note": ""}

    def open_page():
        if open_url(url) is None:
            browser["note"] = ("\n※ Chrome·Edge를 찾지 못해 기본 브라우저로 열었습니다. Internet Explorer에서는 "
                               "동작하지 않습니다.")

    bar = tk.Frame(root)
    bar.pack(pady=(0, 12))
    for text, command in (("화면 열기", open_page), ("엑셀 파일 선택", choose), ("종료", root.destroy)):
        tk.Button(bar, text=text, width=14, command=command).pack(side="left", padx=5)

    def update():
        status = f"엑셀을 읽지 못했습니다: {state['error']}" if state["error"] else "정상 (엑셀 저장 시 자동 반영)"
        newest = None if args.xlsx else latest_excel()
        if newest and newest.resolve() != state["path"].resolve():
            status += f"\n※ 지금 파일은 최신 저장본이 아닙니다. 최신: {newest.name}"
        info.config(text=f"엑셀: {state['path']}\n상태: {status}\n주소: {url}\n"
                         "사용하는 동안 이 창을 닫지 마십시오." + browser["note"])
        root.after(500, update)

    def start():
        if not state["path"].exists():
            choose()
        refresh()
        if state["html"] and not args.no_browser:
            open_page()
            opened = True
        else:
            opened = False
        if not opened and not args.no_browser:  # 처음에 못 읽었으면 읽히는 즉시 화면을 연다
            def wait():
                if state["html"]:
                    open_page()
                else:
                    root.after(1000, wait)
            wait()

    update()
    root.after(100, start)
    root.mainloop()


def main():
    try:
        server = Server(("127.0.0.1", args.port), Handler)
    except OSError:
        server = Server(("127.0.0.1", 0), Handler)
    url = f"http://127.0.0.1:{server.server_address[1]}/"
    if args.no_gui:
        refresh()
        print(f"검량선 뷰어: {url}  {state['error'] or ''}", flush=True)
        if not args.no_browser:
            open_url(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
    else:
        threading.Thread(target=server.serve_forever, daemon=True).start()
        window(url)
        server.shutdown()


if __name__ == "__main__":
    main()
