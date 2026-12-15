# -*- coding: utf-8 -*-
"""HWP 변환기 v1.0.0 - 한글(HWP) 문서를 PDF·HWPX로 일괄 변환해 원본 폴더에 저장한다.

실행 방식
  * 창 모드(기본): pywebview 창. 끌어다 놓은 파일·폴더의 실제 경로를 받아 원본 폴더에 바로 저장.
  * 브라우저 모드(대체): pywebview가 없을 때 기본 브라우저로 열림. 파일·폴더 선택 버튼으로 추가.
명령줄로 넘긴 경로(탐색기 '보내기' 메뉴 등)는 시작하자마자 변환 대기 목록에 올라간다.
"""
import os
import sys
import json
import time
import socket
import secrets
import threading
import traceback
import subprocess
import webbrowser
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import converter as cv  # noqa: E402

TITLE = 'HWP 변환기'
UI_FILE = os.path.join(BASE, 'ui', 'index.html')
ICON_FILE = os.path.join(BASE, 'icon.ico')
IPC_PORT = 51932          # 이미 켜진 앱에 경로를 넘길 때 쓰는 로컬 포트
APP_ID = 'jkwoo.HwpConverter'


def _data_dir():
    try:
        probe = os.path.join(BASE, '.write_test')
        with open(probe, 'w') as f:
            f.write('ok')
        os.remove(probe)
        return BASE
    except OSError:
        d = os.path.join(os.environ.get('APPDATA') or os.path.expanduser('~'), 'HWP변환기')
        os.makedirs(d, exist_ok=True)
        return d


DATA_DIR = _data_dir()
LOG_DIR = os.path.join(DATA_DIR, 'logs')
SETTINGS_FILE = os.path.join(DATA_DIR, 'settings.json')


def _redirect_output_if_windowless():
    # pythonw로 실행하면 콘솔이 없으므로 오류를 파일에 남긴다
    if sys.stderr is None or sys.stdout is None:
        os.makedirs(LOG_DIR, exist_ok=True)
        f = open(os.path.join(LOG_DIR, 'app_error.log'), 'a', encoding='utf-8', buffering=1)
        sys.stdout = sys.stderr = f


class SettingsStore:
    def __init__(self, path):
        self.path = path
        self._lock = threading.Lock()
        self._data = dict(cv.DEFAULT_SETTINGS)
        try:
            with open(path, encoding='utf-8') as f:
                saved = json.load(f)
            for k, v in saved.items():
                if k in self._data and isinstance(v, type(self._data[k])):
                    self._data[k] = v
        except Exception:
            pass

    def get(self):
        with self._lock:
            return dict(self._data)

    def update(self, patch):
        with self._lock:
            for k, v in (patch or {}).items():
                if k in self._data and isinstance(v, type(self._data[k])):
                    self._data[k] = v
            data = dict(self._data)
        try:
            with open(self.path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except OSError:
            pass
        return data


class Api:
    """화면(JS)에서 부르는 기능. 밑줄로 시작하는 속성은 화면에 노출되지 않는다."""

    def __init__(self, mode, initial_paths):
        self._mode = mode
        self._store = SettingsStore(SETTINGS_FILE)
        self._jobs = cv.JobManager(self._store.get, LOG_DIR)
        self._incoming = list(initial_paths or [])
        self._in_lock = threading.Lock()
        self._dialog_lock = threading.Lock()
        self._window = None
        self._on_quit = None

    # ---- 내부
    def _push_incoming(self, paths):
        with self._in_lock:
            self._incoming.extend(paths)

    def _pop_incoming(self):
        with self._in_lock:
            p, self._incoming = self._incoming, []
            return p

    # ---- 화면에서 쓰는 기능
    def init(self):
        return {
            'version': cv.APP_VERSION, 'mode': self._mode, 'settings': self._store.get(),
            'env': cv.check_environment(), 'data_dir': DATA_DIR,
        }

    def scan(self, paths, recursive=None, include_hwpx=None):
        s = self._store.get()
        rec = s['recursive'] if recursive is None else bool(recursive)
        inc = s['include_hwpx_for_pdf'] if include_hwpx is None else bool(include_hwpx)
        exclude = cv.clean_folder_name(s['subfolder']) if s['save_mode'] == 'sub' else None
        return cv.scan_paths(paths, recursive=rec, include_hwpx=inc, exclude_dir=exclude)

    def add_jobs(self, paths, formats, opts=None):
        return self._jobs.add(paths, formats, opts or {})

    def state(self, since=0, epoch=0):
        st = self._jobs.state(int(since or 0), int(epoch or 0))
        st['incoming'] = self._pop_incoming()
        return st

    def cancel(self):
        return self._jobs.cancel()

    def retry_failed(self):
        return self._jobs.retry_failed()

    def clear_finished(self):
        return self._jobs.clear_finished()

    def save_settings(self, patch):
        return self._store.update(patch)

    def pick_files(self):
        return self._dialog('files')

    def pick_folder(self):
        return self._dialog('folder')

    def pick_security_dll(self):
        r = self._dialog('dll')
        return r[0] if r else ''

    def register_security_dll(self, path):
        return cv.register_security_dll(path)

    def open_path(self, path, select=False):
        if not path:
            return False
        path = os.path.normpath(path)
        if sys.platform == 'win32':
            if select and os.path.exists(path):
                subprocess.Popen('explorer /select,"%s"' % path)
            else:
                os.startfile(path if os.path.exists(path) else os.path.dirname(path))
        else:
            print('[open]', path)
        return True

    def open_url(self, url):
        if isinstance(url, str) and url.startswith(('https://', 'http://')):
            webbrowser.open(url)
            return True
        return False

    def open_logs(self):
        os.makedirs(LOG_DIR, exist_ok=True)
        return self.open_path(LOG_DIR)

    def quit(self):
        self._jobs.shutdown()
        if self._on_quit:
            threading.Timer(0.3, self._on_quit).start()
        return True

    # ---- 파일 선택 창
    def _dialog(self, kind):
        with self._dialog_lock:
            if self._window is not None:
                return self._dialog_pywebview(kind)
            return self._dialog_tk(kind)

    def _dialog_pywebview(self, kind):
        import webview
        fd = getattr(webview, 'FileDialog', None)
        open_t = fd.OPEN if fd else webview.OPEN_DIALOG
        folder_t = fd.FOLDER if fd else webview.FOLDER_DIALOG
        if kind == 'files':
            r = self._window.create_file_dialog(open_t, allow_multiple=True,
                                                file_types=('한글 문서 (*.hwp;*.hwpx)', 'All files (*.*)'))
        elif kind == 'dll':
            r = self._window.create_file_dialog(open_t, allow_multiple=False,
                                                file_types=('DLL 파일 (*.dll)', 'All files (*.*)'))
        else:
            r = self._window.create_file_dialog(folder_t)
        if not r:
            return []
        return [r] if isinstance(r, str) else list(r)

    def _dialog_tk(self, kind):
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        try:
            root.attributes('-topmost', True)
        except Exception:
            pass
        try:
            if kind == 'files':
                r = filedialog.askopenfilenames(parent=root, title='변환할 한글 문서 선택',
                                                filetypes=[('한글 문서', '*.hwp *.hwpx'), ('모든 파일', '*.*')])
                return [os.path.normpath(p) for p in r]
            if kind == 'dll':
                r = filedialog.askopenfilename(parent=root, title='보안 모듈 DLL 선택',
                                               filetypes=[('DLL 파일', '*.dll')])
                return [os.path.normpath(r)] if r else []
            r = filedialog.askdirectory(parent=root, title='한글 문서가 있는 폴더 선택')
            return [os.path.normpath(r)] if r else []
        finally:
            root.destroy()


# ---------------------------------------------------------------- 한 번만 실행 (보내기 메뉴용)

def send_to_running_instance(paths):
    """이미 켜진 앱이 있으면 경로를 넘기고 True."""
    try:
        with socket.create_connection(('127.0.0.1', IPC_PORT), timeout=1.5) as s:
            s.sendall(json.dumps({'app': APP_ID, 'paths': paths}, ensure_ascii=False).encode('utf-8'))
            s.shutdown(socket.SHUT_WR)
            return s.recv(16) == b'OK'
    except OSError:
        return False


def start_ipc_listener(api, on_receive=None):
    try:
        srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        srv.bind(('127.0.0.1', IPC_PORT))
        srv.listen(5)
    except OSError:
        return None

    def loop():
        while True:
            try:
                conn, _ = srv.accept()
            except OSError:
                return
            try:
                with conn:
                    conn.settimeout(3)
                    buf = b''
                    while True:
                        chunk = conn.recv(65536)
                        if not chunk:
                            break
                        buf += chunk
                    msg = json.loads(buf.decode('utf-8') or '{}')
                    if msg.get('app') == APP_ID:
                        api._push_incoming([p for p in msg.get('paths', []) if isinstance(p, str)])
                        conn.sendall(b'OK')
                        if on_receive:
                            on_receive()
            except Exception:
                traceback.print_exc()

    threading.Thread(target=loop, name='ipc', daemon=True).start()
    return srv


# ---------------------------------------------------------------- 창 모드 (pywebview)

def _set_window_icon():
    if sys.platform != 'win32' or not os.path.exists(ICON_FILE):
        return
    try:
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        user32.FindWindowW.restype = wintypes.HWND
        user32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
        user32.LoadImageW.restype = wintypes.HANDLE
        user32.LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT,
                                      ctypes.c_int, ctypes.c_int, wintypes.UINT]
        user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        hwnd = user32.FindWindowW(None, TITLE)
        if not hwnd:
            return
        big = user32.LoadImageW(None, ICON_FILE, 1, 32, 32, 0x10)
        small = user32.LoadImageW(None, ICON_FILE, 1, 16, 16, 0x10)
        if big:
            user32.SendMessageW(hwnd, 0x80, 1, big)
        if small:
            user32.SendMessageW(hwnd, 0x80, 0, small)
    except Exception:
        traceback.print_exc()


def run_window(api):
    import webview
    from webview.dom import DOMEventHandler

    if sys.platform == 'win32':
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except Exception:
            pass

    win = webview.create_window(TITLE, url=UI_FILE, js_api=api, width=1140, height=800,
                                min_size=(860, 600), background_color='#F3F5F9')
    api._window = win
    api._on_quit = win.destroy

    def on_drop(e):
        try:
            files = (e.get('dataTransfer') or {}).get('files') or []
            paths = [f.get('pywebviewFullPath') for f in files
                     if isinstance(f, dict) and f.get('pywebviewFullPath')]
            win.evaluate_js('window.app && window.app.onDropPaths(%s, %d)'
                            % (json.dumps(paths, ensure_ascii=False), len(files)))
        except Exception:
            traceback.print_exc()

    def noop(e):
        pass

    bound = {'done': False}

    def on_loaded():
        if bound['done']:
            return
        bound['done'] = True
        doc = win.dom.document
        doc.events.dragenter += DOMEventHandler(noop, True, True)
        doc.events.dragover += DOMEventHandler(noop, True, True, debounce=500)
        doc.events.drop += DOMEventHandler(on_drop, True, True)
        _set_window_icon()
        start_ipc_listener(api, on_receive=bring_front)

    def bring_front():
        try:
            win.restore()
            win.on_top = True
            time.sleep(0.2)
            win.on_top = False
        except Exception:
            pass

    win.events.loaded += on_loaded
    webview.start(debug=os.environ.get('HWPCONV_DEBUG') == '1', private_mode=False)
    # 창을 닫으면 남은 작업을 멈추고 숨겨진 한글을 정리한 뒤 끝낸다
    api._jobs.shutdown()
    api._jobs._thread.join(timeout=10)


# ---------------------------------------------------------------- 브라우저 모드 (대체)

def run_browser(api, open_browser=True, port=0):
    token = secrets.token_urlsafe(16)

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def _send(self, code, body, ctype):
            data = body.encode('utf-8') if isinstance(body, str) else body
            self.send_response(code)
            self.send_header('Content-Type', ctype)
            self.send_header('Content-Length', str(len(data)))
            self.send_header('Cache-Control', 'no-store')
            self.end_headers()
            self.wfile.write(data)

        def do_GET(self):
            if self.path.split('?')[0] in ('/', '/index.html'):
                with open(UI_FILE, encoding='utf-8') as f:
                    html = f.read()
                inject = '<script>window.__HWPCONV__={mode:"browser",token:"%s"};</script>' % token
                html = html.replace('<!--BOOT-->', inject, 1)
                self._send(200, html, 'text/html; charset=utf-8')
            elif self.path == '/icon.ico' and os.path.exists(ICON_FILE):
                with open(ICON_FILE, 'rb') as f:
                    self._send(200, f.read(), 'image/x-icon')
            else:
                self._send(404, 'not found', 'text/plain')

        def do_POST(self):
            name = self.path[len('/api/'):] if self.path.startswith('/api/') else ''
            fn = getattr(api, name, None) if name and not name.startswith('_') else None
            if not callable(fn) or self.headers.get('X-Token') != token:
                self._send(404, '{}', 'application/json')
                return
            try:
                n = int(self.headers.get('Content-Length') or 0)
                body = json.loads(self.rfile.read(n).decode('utf-8') or '{}')
                result = fn(*body.get('args', []))
                payload = {'ok': True, 'result': result}
            except Exception as e:
                traceback.print_exc()
                payload = {'ok': False, 'error': str(e)}
            self._send(200, json.dumps(payload, ensure_ascii=False), 'application/json; charset=utf-8')

    server = ThreadingHTTPServer(('127.0.0.1', port), Handler)
    url = 'http://127.0.0.1:%d/' % server.server_address[1]
    api._on_quit = server.shutdown
    start_ipc_listener(api, on_receive=(lambda: webbrowser.open(url)) if open_browser else None)
    print('HWP 변환기 브라우저 모드:', url, flush=True)
    if open_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        api._jobs.shutdown()
        api._jobs._thread.join(timeout=10)
    return url


# ---------------------------------------------------------------- 시작

def main(argv=None):
    argv = list(sys.argv if argv is None else argv)
    _redirect_output_if_windowless()
    flags = {a for a in argv[1:] if a.startswith('--')}
    paths = [os.path.abspath(a) for a in argv[1:] if not a.startswith('--')]

    # 이미 켜져 있으면 경로만 넘기고 끝낸다 (탐색기 '보내기'로 여러 번 보낼 때)
    if send_to_running_instance(paths):
        return

    mode = 'browser' if '--browser' in flags else 'window'
    if mode == 'window':
        try:
            import webview  # noqa: F401
        except Exception:
            mode = 'browser'

    api = Api(mode, paths)
    if mode == 'window':
        try:
            run_window(api)
            return
        except Exception:
            traceback.print_exc()
            api._mode = 'browser'
            api._window = None
    run_browser(api, open_browser='--no-open' not in flags,
                port=int(os.environ.get('HWPCONV_PORT', '0')))


if __name__ == '__main__':
    main()
