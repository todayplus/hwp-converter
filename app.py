# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 v1.4.0 - HWP·DOC(한글·Word) 문서를 PDF·HWP·HWPX·DOCX·TXT로 일괄 변환해 원본 폴더에 저장한다.

실행 방식
  * 창 모드(기본): pywebview 창. 끌어다 놓은 파일·폴더의 실제 경로를 받아 원본 폴더에 바로 저장.
  * 브라우저 모드(대체): pywebview가 없을 때 기본 브라우저로 열림. 파일·폴더 선택 버튼으로 추가.
명령줄로 넘긴 경로(탐색기 '보내기' 메뉴 등)는 시작하자마자 변환 대기 목록에 올라간다.
GitHub에 새 버전이 올라오면 updater.py가 받아 두고, 다음 실행 때(start.py) 적용한다.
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
import watcher as wt  # noqa: E402
import updater as up  # noqa: E402

TITLE = 'HWP&DOC 변환기'
UI_FILE = os.path.join(BASE, 'ui', 'index.html')
ICON_FILE = os.path.join(BASE, 'icon.ico')
IPC_PORT = 51932          # 이미 켜진 앱에 경로를 넘길 때 쓰는 로컬 포트
APP_ID = 'jkwoo.HwpConverter'


DATA_DIR = up.data_dir(BASE)   # 앱 폴더에 쓸 수 있으면 앱 폴더, 아니면 %APPDATA%\HWP변환기
LOG_DIR = os.path.join(DATA_DIR, 'logs')
SETTINGS_FILE = os.path.join(DATA_DIR, 'settings.json')
WATCH_STATE_FILE = os.path.join(DATA_DIR, 'watch_state.json')
ENTRY_FILE = os.path.join(BASE, 'HWP변환기.pyw')
AUTOSTART_NAME = 'HWP&DOC 변환기 자동실행.lnk'
OLD_AUTOSTART_NAMES = ['HWP 변환기 자동실행.lnk']  # v1.2.0 이전 이름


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
        except Exception:
            saved = {}
        # v1.0 설정 이어받기
        old = saved.get('ask_mode')
        if old in ('pdf', 'hwpx', 'both'):
            saved['ask_mode'] = 'fixed'
            saved['fixed_formats'] = ['pdf', 'hwpx'] if old == 'both' else [old]
        if 'last_format' in saved and 'last_formats' not in saved:
            lf = saved['last_format']
            saved['last_formats'] = ['pdf', 'hwpx'] if lf == 'both' else [lf]
        for k, v in saved.items():
            if k in self._data and isinstance(v, type(self._data[k])):
                self._data[k] = v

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
        self._watcher = wt.FolderWatcher(self._store.get, self._jobs, WATCH_STATE_FILE)
        self._incoming = list(initial_paths or [])
        self._in_lock = threading.Lock()
        self._dialog_lock = threading.Lock()
        self._window = None
        self._on_quit = None
        self._updater = up.Updater(BASE, self._store.get, busy=self._jobs.busy)
        self._updater.start()
        if self._store.get().get('autostart'):  # 이름이 바뀐 자동 실행 바로가기 다시 만들기
            try:
                startup = os.path.join(os.environ.get('APPDATA', ''), 'Microsoft', 'Windows', 'Start Menu',
                                       'Programs', 'Startup')
                if sys.platform == 'win32' and any(os.path.exists(os.path.join(startup, n))
                                                   for n in OLD_AUTOSTART_NAMES):
                    self.set_autostart(True)
            except Exception:
                traceback.print_exc()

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
            'default_case_regex': cv.DEFAULT_CASE_REGEX, 'sample_path': SAMPLE_PATH,
            'update': self._updater.status(), 'applied': self._updater.applied, 'install': install_info(),
        }

    def scan(self, paths, recursive=None, include_hwpx=None, include_word=None):
        s = self._store.get()
        rec = s['recursive'] if recursive is None else bool(recursive)
        inc = s['include_hwpx_for_pdf'] if include_hwpx is None else bool(include_hwpx)
        exclude = cv.clean_folder_name(s['subfolder']) if s['save_mode'] == 'sub' else None
        word = s['include_word'] if include_word is None else bool(include_word)
        return cv.scan_paths(paths, recursive=rec, include_hwpx=inc, include_word=word, exclude_dir=exclude)

    def add_jobs(self, paths, formats, opts=None):
        return self._jobs.add(paths, formats, opts or {})['added']

    def state(self, since=0, epoch=0):
        st = self._jobs.state(int(since or 0), int(epoch or 0))
        st['incoming'] = self._pop_incoming()
        s = self._store.get()
        st['watch'] = {
            'enabled': s['watch_enabled'], 'interval': s['watch_interval'],
            'active': sum(1 for w in s['watch_folders'] if w.get('enabled', True)),
            'last_scan': self._watcher.status['last_scan'], 'error': self._watcher.status['error'],
        }
        st['update'] = self._updater.status()
        return st

    # ---- 자동 업데이트
    def check_update(self):
        """'지금 확인': 자동 모드면 새 버전을 바로 받아 두고, 알림만 모드면 확인만 한다."""
        mode = self._store.get().get('auto_update', 'auto')
        return self._updater.check(download=(mode == 'auto'), force=True)

    def download_update(self):
        st = self._updater.check(download=True, force=True)
        return st

    def restart_for_update(self):
        if self._jobs.busy():
            return {'ok': False, 'msg': '변환이 진행 중입니다. 모두 끝난 뒤 다시 누르세요.'}
        if self._updater.status()['state'] != 'ready':
            return {'ok': False, 'msg': '받아 둔 새 버전이 없습니다.'}
        args = [sys.executable, ENTRY_FILE, '--after-update']
        if self._mode == 'browser':
            args.append('--browser')
        kw = {'cwd': BASE, 'close_fds': True}
        if sys.platform == 'win32':
            kw['creationflags'] = 0x00000008 | 0x00000200   # 이 앱이 닫혀도 계속 실행되게
        else:
            kw['start_new_session'] = True
        try:
            subprocess.Popen(args, **kw)
        except OSError as e:
            return {'ok': False, 'msg': '다시 시작하지 못했습니다: %s' % e}
        self.quit()
        return {'ok': True, 'mode': self._mode}

    def open_changelog(self):
        return self.open_url(up.CHANGELOG_URL)

    # ---- 파일 이름 규칙 미리보기
    def preview_name(self, pattern, date_format, case_regex, samples=None, ext='.pdf'):
        opts = {'date_format': date_format, 'case_regex': case_regex}
        out = []
        for p in (samples or [SAMPLE_PATH])[:3]:
            out.append({'src': os.path.basename(p), 'case': cv.detect_case_no(p, case_regex),
                        'out': cv.render_name(pattern, p, opts) + ext})
        return out

    def preview_merge_name(self, pattern, date_format, case_regex, folder=None):
        folder = folder or os.path.dirname(SAMPLE_PATH)
        pseudo = os.path.join(folder, os.path.basename(folder) + '.pdf')
        return cv.render_name(pattern or '{폴더}_합본', pseudo,
                              {'date_format': date_format, 'case_regex': case_regex}) + '.pdf'

    # ---- 감시 폴더
    def add_watch_folder(self, path, formats, recursive=False, include_existing=False):
        path = os.path.normpath((path or '').strip().strip('"'))
        if not os.path.isdir(path):
            raise ValueError('폴더를 찾을 수 없습니다: %s' % path)
        s = self._store.get()
        folders = [w for w in s['watch_folders'] if os.path.normcase(w.get('path', '')) != os.path.normcase(path)]
        formats = [f for f in cv.FORMAT_ORDER if f in (formats or [])] or ['pdf']
        baseline = 0
        if not include_existing:
            baseline = self._watcher.baseline(path, bool(recursive), s['include_hwpx_for_pdf'], s['include_word'])
        else:
            self._watcher.forget(path)
        folders.append({'path': path, 'formats': formats, 'recursive': bool(recursive), 'enabled': True})
        data = self._store.update({'watch_folders': folders})
        self._watcher.poke()
        return {'settings': data, 'baseline': baseline}

    def update_watch_folder(self, path, patch):
        s = self._store.get()
        folders = []
        for w in s['watch_folders']:
            w = dict(w)
            if os.path.normcase(w.get('path', '')) == os.path.normcase(path):
                for k in ('formats', 'recursive', 'enabled'):
                    if k in (patch or {}):
                        w[k] = patch[k]
                w['formats'] = [f for f in cv.FORMAT_ORDER if f in w.get('formats', [])] or ['pdf']
            folders.append(w)
        data = self._store.update({'watch_folders': folders})
        self._watcher.poke()
        return data

    def remove_watch_folder(self, path):
        s = self._store.get()
        folders = [w for w in s['watch_folders'] if os.path.normcase(w.get('path', '')) != os.path.normcase(path)]
        return self._store.update({'watch_folders': folders})

    def scan_watch_now(self):
        self._watcher.poke()
        return True

    # ---- 윈도우 시작 시 자동 실행
    def set_autostart(self, enabled):
        enabled = bool(enabled)
        if sys.platform == 'win32':
            startup = os.path.join(os.environ.get('APPDATA', ''), 'Microsoft', 'Windows', 'Start Menu',
                                   'Programs', 'Startup')
            link = os.path.join(startup, AUTOSTART_NAME)
            for old in OLD_AUTOSTART_NAMES:  # 예전 이름의 바로가기는 정리
                if os.path.exists(os.path.join(startup, old)):
                    os.remove(os.path.join(startup, old))
            if enabled:
                pythonw = os.path.join(os.path.dirname(sys.executable), 'pythonw.exe')
                if not os.path.exists(pythonw):
                    pythonw = sys.executable
                make_shortcut(link, pythonw, '"%s" --minimized' % ENTRY_FILE, BASE, ICON_FILE)
            elif os.path.exists(link):
                os.remove(link)
        return self._store.update({'autostart': enabled})

    def cancel(self):
        return self._jobs.cancel()

    def retry_failed(self):
        return self._jobs.retry_failed()

    def clear_finished(self):
        return self._jobs.clear_finished()

    def save_settings(self, patch):
        before = self._store.get().get('auto_update')
        data = self._store.update(patch)
        if before == 'off' and data.get('auto_update') != 'off':
            self._updater.check_soon()
        return data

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
                                                file_types=('HWP DOC 문서 (*.hwp;*.hwpx;*.doc;*.docx)', '한글 문서 (*.hwp;*.hwpx)',
                                                            'Word 문서 (*.doc;*.docx)', 'All files (*.*)'))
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
                r = filedialog.askopenfilenames(parent=root, title='변환할 문서 선택',
                                                filetypes=[('HWP·DOC 문서', '*.hwp *.hwpx *.doc *.docx'), ('모든 파일', '*.*')])
                return [os.path.normpath(p) for p in r]
            if kind == 'dll':
                r = filedialog.askopenfilename(parent=root, title='보안 모듈 DLL 선택',
                                               filetypes=[('DLL 파일', '*.dll')])
                return [os.path.normpath(r)] if r else []
            r = filedialog.askdirectory(parent=root, title='한글 문서가 있는 폴더 선택')
            return [os.path.normpath(r)] if r else []
        finally:
            root.destroy()


def install_info():
    """설치형(%LOCALAPPDATA%\\Programs)인지, 어디에 있는지."""
    info = up._read_json(os.path.join(BASE, '.install.json'), {}) or {}
    return {'path': BASE, 'installed': bool(info.get('installed_at')), 'dev': up.is_dev_copy(BASE),
            'can_write': up.writable(BASE)}


SAMPLE_PATH = os.path.join('D:' + os.sep if sys.platform == 'win32' else os.sep, '사건',
                           'SP26-144 항균 흡입 모듈', '명세서.hwp')


def make_shortcut(link, target, args, workdir, icon):
    """PowerShell로 바로가기(.lnk)를 만든다. 경로는 환경 변수로 넘겨 한글·공백 문제를 피한다."""
    env = dict(os.environ, HC_LINK=link, HC_TARGET=target, HC_ARGS=args, HC_DIR=workdir, HC_ICON=icon)
    ps = ('$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut($env:HC_LINK); '
          '$s.TargetPath = $env:HC_TARGET; $s.Arguments = $env:HC_ARGS; $s.WorkingDirectory = $env:HC_DIR; '
          '$s.IconLocation = $env:HC_ICON + ",0"; $s.WindowStyle = 7; $s.Save()')
    r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ps], env=env,
                       capture_output=True, text=True, creationflags=0x08000000)
    if r.returncode != 0 or not os.path.exists(link):
        raise RuntimeError('바로가기를 만들지 못했습니다: %s' % (r.stderr or '').strip()[:200])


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


def run_window(api, minimized=False):
    import webview
    from webview.dom import DOMEventHandler

    if sys.platform == 'win32':
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
        except Exception:
            pass

    win = webview.create_window(TITLE, url=UI_FILE, js_api=api, width=1180, height=820,
                                min_size=(900, 620), background_color='#F3F5F9', minimized=minimized)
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
    webview.start(debug=os.environ.get('HWPCONV_DEBUG') == '1', private_mode=True)  # 화면 캐시를 남기지 않음 (업데이트 후 옛 화면 방지)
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
    print('HWP&DOC 변환기 브라우저 모드:', url, flush=True)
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
    if '--after-update' in flags:
        up.wait_previous_exit()          # '지금 재시작': 이전 창이 완전히 닫힐 때까지 기다림
    elif send_to_running_instance(paths):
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
            run_window(api, minimized='--minimized' in flags)
            return
        except Exception:
            traceback.print_exc()
            api._mode = 'browser'
            api._window = None
    run_browser(api, open_browser='--no-open' not in flags and '--minimized' not in flags,
                port=int(os.environ.get('HWPCONV_PORT', '0')))


if __name__ == '__main__':
    main()
