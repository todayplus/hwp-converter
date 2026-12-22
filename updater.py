# -*- coding: utf-8 -*-
"""자동 업데이트 — GitHub 저장소(todayplus/hwp-converter)의 main에 새 버전이 올라오면 받아 두었다가 적용한다.

흐름
  1. check()     : version.json(작은 파일)을 읽어 지금 버전보다 새 버전인지 본다.
  2. download()  : 저장소 zip을 받아 검사(필수 파일·파이썬 문법·버전 번호)한 뒤 update\\staged 에 풀어 둔다.
  3. apply_staged(): 앱을 켤 때(HWP변환기.pyw) 화면을 띄우기 전에 앱 파일을 바꾼다.
     설정·감시 기록·변환 기록은 건드리지 않고, 중간에 실패하면 이전 파일로 되돌린다.

배포하는 쪽은 converter.py의 APP_VERSION과 version.json의 version을 함께 올리고 main에 올리면 된다.
"""
import os
import re
import io
import sys
import json
import time
import shutil
import socket
import zipfile
import threading
import traceback
import subprocess
import urllib.request

REPO = 'todayplus/hwp-converter'
BRANCH = 'main'
PAGE_URL = 'https://github.com/%s' % REPO
CHANGELOG_URL = PAGE_URL + '/blob/%s/CHANGELOG.md' % BRANCH
VERSION_URL = os.environ.get('HWPCONV_UPDATE_VERSION_URL') or \
    'https://raw.githubusercontent.com/%s/%s/version.json' % (REPO, BRANCH)
ZIP_URL = os.environ.get('HWPCONV_UPDATE_ZIP_URL') or \
    'https://codeload.github.com/%s/zip/refs/heads/%s' % (REPO, BRANCH)

IPC_PORT = 51932                       # app.py와 같은 값 (켜져 있는 앱 확인용)
CHECK_EVERY_SEC = 6 * 3600             # 켜 둔 동안 6시간마다 확인
FIRST_CHECK_DELAY = float(os.environ.get('HWPCONV_UPDATE_DELAY', '8'))
MAX_ZIP = 30 * 1024 * 1024
REQUIRED = ('app.py', 'converter.py', 'updater.py', 'start.py', 'HWP변환기.pyw', 'ui/index.html')
# 업데이트가 절대 건드리지 않는 것: 사용자 설정·기록·파이썬 경로·설치 정보
KEEP_FILES = {'settings.json', 'watch_state.json', 'python_path.txt', '.install.json'}
KEEP_DIRS = {'logs', 'update', '__pycache__'}
UNINSTALL_KEY = r'Software\Microsoft\Windows\CurrentVersion\Uninstall\HwpDocConverter'
UA = 'HWPDOC-Converter-Updater'
NO_WINDOW = 0x08000000 if sys.platform == 'win32' else 0


# ---------------------------------------------------------------- 공통

def data_dir(base):
    """app.py와 같은 규칙: 앱 폴더에 쓸 수 있으면 앱 폴더, 아니면 %APPDATA%\\HWP변환기."""
    if writable(base):
        return base
    d = os.path.join(os.environ.get('APPDATA') or os.path.expanduser('~'), 'HWP변환기')
    os.makedirs(d, exist_ok=True)
    return d


def writable(folder):
    try:
        probe = os.path.join(folder, '.write_test')
        with open(probe, 'w') as f:
            f.write('ok')
        os.remove(probe)
        return True
    except OSError:
        return False


def vtuple(v):
    nums = re.findall(r'\d+', str(v or ''))
    return tuple(int(x) for x in nums[:4]) or (0,)


def newer(a, b):
    """a가 b보다 새 버전이면 True."""
    return vtuple(a) > vtuple(b)


def version_in_source(text):
    m = re.search(r'''^APP_VERSION\s*=\s*['"]([0-9][0-9.]*)['"]''', text, re.M)
    return m.group(1) if m else ''


def current_version(base):
    try:
        with open(os.path.join(base, 'converter.py'), encoding='utf-8') as f:
            return version_in_source(f.read())
    except OSError:
        return ''


def is_dev_copy(base):
    """git으로 받은 개발용 폴더에는 자동 업데이트를 적용하지 않는다."""
    return os.path.exists(os.path.join(base, '.git'))


def is_app_file(rel):
    """업데이트·설치 대상인 앱 파일인지 (rel은 / 구분 상대 경로)."""
    parts = rel.split('/')
    if not rel or rel.endswith('/') or any(p in ('', '.', '..') for p in parts):
        return False
    if any(p.startswith('.') for p in parts):            # .gitignore, .github/ 등
        return False
    if parts[0] in KEEP_DIRS or (len(parts) == 1 and parts[0] in KEEP_FILES):
        return False
    if parts[-1].startswith('~hwpconv_') or parts[-1].endswith('.pyc'):
        return False
    return True


def list_app_files(folder):
    out = []
    for root, dirs, files in os.walk(folder):
        rel_root = os.path.relpath(root, folder).replace(os.sep, '/')
        rel_root = '' if rel_root == '.' else rel_root + '/'
        dirs[:] = [d for d in dirs if is_app_file(rel_root + d + '/x')]
        for n in files:
            rel = rel_root + n
            if is_app_file(rel):
                out.append(rel)
    return sorted(out)


def _read_json(path, default=None):
    try:
        with open(path, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return default


def _write_json(path, data):
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def _rmtree(path):
    if os.path.isdir(path):
        shutil.rmtree(path, ignore_errors=True)


def _safe_remove(path):
    try:
        os.remove(path)
    except OSError:
        pass


def instance_running(timeout=0.4):
    try:
        with socket.create_connection(('127.0.0.1', IPC_PORT), timeout=timeout):
            return True
    except OSError:
        return False


def wait_previous_exit(limit=25):
    """'지금 재시작'으로 띄운 새 앱이 이전 앱이 완전히 닫힐 때까지 기다린다."""
    end = time.time() + limit
    while time.time() < end and instance_running():
        time.sleep(0.3)


# ---------------------------------------------------------------- 내려받기

def http_get(url, timeout=20, limit=MAX_ZIP):
    """urllib로 받고, 회사 프록시(PAC) 등으로 실패하면 윈도우 PowerShell로 한 번 더 받는다."""
    req = urllib.request.Request(url, headers={'User-Agent': UA, 'Cache-Control': 'no-cache'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            data = r.read(limit + 1)
        if len(data) > limit:
            raise RuntimeError('받은 파일이 너무 큽니다')
        return data
    except Exception as first:
        if sys.platform != 'win32' or url.startswith('http://127.0.0.1'):
            raise
        tmp = os.path.join(os.environ.get('TEMP') or '.', 'hwpconv_dl_%d.bin' % os.getpid())
        ps = ('$ProgressPreference="SilentlyContinue"; [Net.ServicePointManager]::SecurityProtocol = '
              '[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing -Uri $env:HC_URL '
              '-OutFile $env:HC_OUT -TimeoutSec %d -Headers @{"User-Agent"="%s"}' % (timeout, UA))
        try:
            r = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ps],
                               env=dict(os.environ, HC_URL=url, HC_OUT=tmp), capture_output=True,
                               timeout=timeout + 30, creationflags=NO_WINDOW)
            if r.returncode != 0 or not os.path.exists(tmp):
                raise first
            if os.path.getsize(tmp) > limit:
                raise RuntimeError('받은 파일이 너무 큽니다')
            with open(tmp, 'rb') as f:
                return f.read()
        finally:
            _safe_remove(tmp)


def fetch_latest(timeout=15):
    url = VERSION_URL + ('&' if '?' in VERSION_URL else '?') + 't=%d' % (time.time() // 60)
    info = json.loads(http_get(url, timeout=timeout, limit=256 * 1024).decode('utf-8-sig'))
    if not isinstance(info, dict) or not vtuple(info.get('version')) > (0,):
        raise RuntimeError('version.json 형식이 올바르지 않습니다')
    notes = info.get('notes') or []
    info['notes'] = [str(n) for n in notes][:12] if isinstance(notes, list) else [str(notes)]
    return info


def unpack_package(data, dest):
    """GitHub zip을 검사해 dest에 푼다. 돌려주는 값: (버전, 파일 목록)."""
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise RuntimeError('받은 파일이 zip이 아닙니다 (인터넷 연결이나 회사 보안 프로그램을 확인하세요)')
    names = [n for n in zf.namelist() if not n.endswith('/')]
    if not names:
        raise RuntimeError('빈 zip입니다')
    prefix = names[0].split('/')[0] + '/'
    if not all(n.startswith(prefix) for n in names):
        prefix = ''
    files = {}
    for n in names:
        rel = n[len(prefix):]
        if is_app_file(rel):
            files[rel] = n
    missing = [r for r in REQUIRED if r not in files]
    if missing:
        raise RuntimeError('필수 파일이 빠져 있습니다: ' + ', '.join(missing))
    total = sum(zf.getinfo(files[r]).file_size for r in files)
    if total > 4 * MAX_ZIP:
        raise RuntimeError('압축을 푼 크기가 너무 큽니다')
    version = version_in_source(zf.read(files['converter.py']).decode('utf-8'))
    if not version:
        raise RuntimeError('converter.py에서 버전을 찾지 못했습니다')
    for rel in files:                                     # 파이썬 문법 검사 — 깨진 파일은 받지 않는다
        if rel.endswith(('.py', '.pyw')):
            try:
                compile(zf.read(files[rel]).decode('utf-8'), rel, 'exec')
            except (SyntaxError, UnicodeDecodeError, ValueError) as e:
                raise RuntimeError('새 버전 파일에 오류가 있어 받지 않았습니다 (%s %s)' % (rel, getattr(e, 'lineno', '') or ''))
    _rmtree(dest)
    for rel, n in files.items():
        out = os.path.join(dest, *rel.split('/'))
        os.makedirs(os.path.dirname(out), exist_ok=True)
        with zf.open(n) as src, open(out, 'wb') as dst:
            shutil.copyfileobj(src, dst)
    return version, sorted(files)


# ---------------------------------------------------------------- 적용 (앱을 켤 때)

def _pythonw_to_python(exe):
    d, n = os.path.split(exe)
    if n.lower() == 'pythonw.exe' and os.path.exists(os.path.join(d, 'python.exe')):
        return os.path.join(d, 'python.exe')
    return exe


def ensure_packages(pip_list, log=print):
    """새 버전에 필요한 파이썬 패키지가 없으면 설치한다. pip_list: [[모듈, 패키지], ...]"""
    import importlib.util
    need = []
    for item in pip_list or []:
        try:
            mod, pkg = item
        except (TypeError, ValueError):
            continue
        try:
            if importlib.util.find_spec(mod) is None:
                need.append(pkg)
        except (ImportError, ValueError):
            need.append(pkg)
    if not need:
        return True
    log('패키지 설치: ' + ', '.join(need))
    try:
        r = subprocess.run([_pythonw_to_python(sys.executable), '-m', 'pip', 'install', '--upgrade'] + need,
                           capture_output=True, text=True, timeout=600, creationflags=NO_WINDOW)
        if r.returncode != 0:
            log('패키지 설치 실패: ' + (r.stderr or r.stdout or '')[-500:])
        return r.returncode == 0
    except Exception as e:
        log('패키지 설치 실패: %s' % e)
        return False


def set_registry_version(version):
    if sys.platform != 'win32':
        return
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY, 0, winreg.KEY_SET_VALUE) as k:
            winreg.SetValueEx(k, 'DisplayVersion', 0, winreg.REG_SZ, version)
    except OSError:
        pass


def _log_to(up_dir):
    def log(msg):
        try:
            os.makedirs(up_dir, exist_ok=True)
            with open(os.path.join(up_dir, 'update.log'), 'a', encoding='utf-8') as f:
                f.write('%s  %s\n' % (time.strftime('%Y-%m-%d %H:%M:%S'), msg))
        except OSError:
            pass
    return log


def apply_staged(base):
    """받아 둔 새 버전이 있으면 앱 파일을 바꾼다. 결과: None(할 일 없음) 또는 {'ok':..., 'from':..., 'to':...}"""
    up = os.path.join(data_dir(base), 'update')
    info = _read_json(os.path.join(up, 'staged.json'))
    staged = os.path.join(up, 'staged')
    if not info or not os.path.isdir(staged):
        return None
    log = _log_to(up)
    cur = current_version(base)
    new = str(info.get('version') or '')
    if not newer(new, cur) or is_dev_copy(base):
        clear_staged(up)
        return None
    if not writable(base):
        log('앱 폴더에 쓸 수 없어 업데이트하지 못했습니다: %s' % base)
        return {'ok': False, 'from': cur, 'to': new, 'error': '앱 폴더에 쓸 수 없습니다'}
    files = [r for r in info.get('files') or [] if is_app_file(r)]
    if not files or any(not os.path.isfile(os.path.join(staged, *r.split('/'))) for r in files):
        log('받아 둔 파일이 온전하지 않아 버렸습니다 (v%s)' % new)
        clear_staged(up)
        return None

    backup = os.path.join(up, 'backup')
    _rmtree(backup)
    manifest = _read_json(os.path.join(base, '.install.json'), {}) or {}
    old_files = set(manifest.get('files') or [])
    done = []                                             # (상대 경로, 원래 있었는지)
    try:
        for rel in files:
            dst = os.path.join(base, *rel.split('/'))
            existed = os.path.exists(dst)
            if existed:
                bk = os.path.join(backup, *rel.split('/'))
                os.makedirs(os.path.dirname(bk), exist_ok=True)
                shutil.copyfile(dst, bk)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            tmp = dst + '.~upd'
            shutil.copyfile(os.path.join(staged, *rel.split('/')), tmp)   # 수정 시각이 지금이 되어 .pyc가 새로 만들어짐
            os.replace(tmp, dst)
            done.append((rel, existed))
        removed = []
        for rel in sorted(old_files - set(files)):        # 새 버전에서 빠진 파일 정리
            p = os.path.join(base, *rel.split('/'))
            if is_app_file(rel) and os.path.isfile(p):
                bk = os.path.join(backup, *rel.split('/'))
                os.makedirs(os.path.dirname(bk), exist_ok=True)
                shutil.move(p, bk)
                removed.append(rel)
    except Exception as e:
        log('업데이트 중 오류 — 이전 파일로 되돌립니다: %s' % e)
        for rel, existed in reversed(done):
            dst = os.path.join(base, *rel.split('/'))
            try:
                if existed:
                    shutil.copyfile(os.path.join(backup, *rel.split('/')), dst)
                else:
                    os.remove(dst)
            except OSError:
                log('되돌리지 못한 파일: ' + rel)
        _write_json(os.path.join(up, 'failed.json'), {'version': new, 'error': str(e), 'at': time.time()})
        clear_staged(up)
        return {'ok': False, 'from': cur, 'to': new, 'error': str(e)}

    manifest.update({'version': new, 'files': files, 'updated_at': time.strftime('%Y-%m-%d %H:%M:%S')})
    _write_json(os.path.join(base, '.install.json'), manifest)
    result = {'ok': True, 'from': cur, 'to': new, 'notes': info.get('notes') or [], 'at': time.time(),
              'removed': removed}
    _write_json(os.path.join(up, 'last_applied.json'), result)
    _safe_remove(os.path.join(up, 'failed.json'))
    clear_staged(up)
    log('v%s → v%s 업데이트 완료 (%d개 파일)' % (cur, new, len(files)))
    ensure_packages(info.get('pip'), log)
    set_registry_version(new)
    return result


def clear_staged(up):
    _safe_remove(os.path.join(up, 'staged.json'))
    _rmtree(os.path.join(up, 'staged'))


def launch_apply(base):
    """HWP변환기.pyw가 부른다: 다른 창이 켜져 있지 않을 때만 받아 둔 업데이트를 적용한다."""
    try:
        if '--after-update' in sys.argv:
            wait_previous_exit()
        if instance_running():
            return None
        return apply_staged(base)
    except Exception:
        traceback.print_exc()
        return None


# ---------------------------------------------------------------- 켜 둔 앱에서 확인·내려받기

class Updater:
    def __init__(self, base, get_settings, busy=lambda: False):
        self.base = base
        self.up = os.path.join(data_dir(base), 'update')
        self._get_settings = get_settings
        self._busy = busy
        self._lock = threading.Lock()
        self._wake = threading.Event()
        self._log = _log_to(self.up)
        self.current = current_version(base)
        self.dev = is_dev_copy(base)
        self.can_write = writable(base)
        self.st = {'state': 'idle', 'latest': '', 'notes': [], 'date': '', 'checked_at': 0, 'error': '',
                   'ready': '', 'ready_notes': []}
        staged = _read_json(os.path.join(self.up, 'staged.json'))
        if staged and newer(staged.get('version'), self.current) and os.path.isdir(os.path.join(self.up, 'staged')):
            self.st.update(state='ready', ready=staged['version'], latest=staged['version'],
                           ready_notes=staged.get('notes') or [])
        elif staged:
            clear_staged(self.up)
        self.applied = None
        last = _read_json(os.path.join(self.up, 'last_applied.json'))
        if last and last.get('to') == self.current and time.time() - float(last.get('at') or 0) < 3600:
            self.applied = last                           # 방금 업데이트됨 → 화면에 한 번 알림
        failed = _read_json(os.path.join(self.up, 'failed.json'))
        self.failed = failed.get('version') if isinstance(failed, dict) else ''

    # ---- 화면용 상태
    def status(self):
        with self._lock:
            d = dict(self.st)
        d.update(current=self.current, dev=self.dev, can_write=self.can_write, page=PAGE_URL,
                 mode=self._get_settings().get('auto_update', 'auto'))
        return d

    def _set(self, **kw):
        with self._lock:
            self.st.update(kw)

    # ---- 확인 / 받기
    def check(self, download=None, force=False):
        """새 버전 확인. download=True면 새 버전을 바로 받아 둔다(None이면 설정을 따름)."""
        mode = self._get_settings().get('auto_update', 'auto')
        if download is None:
            download = mode == 'auto'
        if self.st['state'] in ('checking', 'downloading'):
            return self.status()
        prev = self.st['state']
        self._set(state='checking', error='')
        try:
            info = fetch_latest()
        except Exception as e:
            self._set(state='ready' if prev == 'ready' else 'error',
                      error='새 버전을 확인하지 못했습니다: %s' % _short_err(e), checked_at=time.time())
            return self.status()
        latest = str(info['version'])
        self._set(latest=latest, notes=info['notes'], date=str(info.get('date') or ''), checked_at=time.time())
        if not newer(latest, self.current):
            self._set(state='latest')
            return self.status()
        if self.st['ready'] and not newer(latest, self.st['ready']):
            self._set(state='ready')
            return self.status()
        if self.dev:
            self._set(state='available', error='개발용 폴더(git)라 자동 업데이트를 하지 않습니다')
            return self.status()
        if not self.can_write:
            self._set(state='available', error='앱 폴더에 쓸 수 없어 자동 업데이트를 할 수 없습니다. 설치.bat으로 다시 설치하세요.')
            return self.status()
        if latest == self.failed and not force:
            self._set(state='available', error='v%s 적용에 실패한 적이 있어 자동으로 받지 않았습니다. ‘지금 확인’을 누르면 다시 시도합니다.' % latest)
            return self.status()
        if not download:
            self._set(state='available')
            return self.status()
        return self.download(info)

    def download(self, info=None):
        if self.dev or not self.can_write:
            return self.status()
        self._set(state='downloading', error='')
        try:
            info = info or fetch_latest()
            data = http_get(ZIP_URL, timeout=60)
            os.makedirs(self.up, exist_ok=True)
            tmp = os.path.join(self.up, 'staged.tmp')
            version, files = unpack_package(data, tmp)
            if not newer(version, self.current):
                _rmtree(tmp)                              # GitHub 쪽 캐시가 아직 옛 zip을 줌 → 다음에 다시
                self._set(state='available', error='GitHub에 새 파일이 아직 반영되지 않았습니다. 잠시 뒤 다시 확인합니다.')
                return self.status()
            notes = info['notes'] if version == str(info.get('version')) else []
            clear_staged(self.up)
            os.replace(tmp, os.path.join(self.up, 'staged'))
            _write_json(os.path.join(self.up, 'staged.json'),
                        {'version': version, 'notes': notes, 'files': files, 'pip': info.get('pip') or [],
                         'downloaded_at': time.time()})
            self.failed = ''
            self._log('v%s 내려받음 (%d개 파일) — 다음 실행 때 적용' % (version, len(files)))
            self._set(state='ready', ready=version, ready_notes=notes, latest=version)
        except Exception as e:
            self._log('내려받기 실패: %s' % e)
            self._set(state='error', error='새 버전을 받지 못했습니다: %s' % _short_err(e))
        return self.status()

    # ---- 배경 확인 (켜 둔 동안 6시간마다)
    def start(self):
        threading.Thread(target=self._loop, name='updater', daemon=True).start()

    def check_soon(self):
        self._wake.set()

    def _loop(self):
        time.sleep(FIRST_CHECK_DELAY)
        while True:
            try:
                if self._get_settings().get('auto_update', 'auto') != 'off':
                    self.check()
            except Exception:
                traceback.print_exc()
            self._wake.wait(CHECK_EVERY_SEC)
            self._wake.clear()


def _short_err(e):
    s = str(e) or e.__class__.__name__
    if 'getaddrinfo' in s or 'Name or service' in s or 'urlopen error' in s:
        return '인터넷에 연결할 수 없습니다'
    return s[:160]
