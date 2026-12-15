# -*- coding: utf-8 -*-
"""HWP 변환기 - 변환 엔진(한글 COM)과 작업 큐.

한글(한컴오피스)이 설치된 윈도우 PC에서 HWPFrame.HwpObject 자동화로
HWP 문서를 PDF 또는 HWPX로 저장한다. 변환 결과는 원본과 같은 폴더(또는
원본 폴더 안의 하위 폴더)에 저장한다.
"""
import os
import sys
import csv
import time
import queue
import random
import string
import threading
import datetime
import traceback

APP_VERSION = '1.0.0'

FORMATS = {
    'pdf': {'label': 'PDF', 'hwp_format': 'PDF', 'ext': '.pdf'},
    'hwpx': {'label': 'HWPX', 'hwp_format': 'HWPX', 'ext': '.hwpx'},
}

DEFAULT_SETTINGS = {
    'ask_mode': 'ask',            # ask(매번 묻기) | pdf | hwpx | both
    'recursive': True,            # 폴더를 넣으면 하위 폴더까지
    'conflict': 'skip',           # 같은 이름 파일: skip | overwrite | rename
    'save_mode': 'same',          # same(원본 폴더) | sub(원본 폴더 안 하위 폴더)
    'subfolder': '변환',
    'hide_hwp': True,             # 변환 중 한글 창 숨기기
    'include_hwpx_for_pdf': False,  # HWPX 파일도 PDF 변환 대상에 포함
    'beep_when_done': True,
    'last_format': 'pdf',         # 형식 선택 창에서 마지막으로 고른 형식
}

SKIP_DIR_NAMES = {'$recycle.bin', 'system volume information', '.git', 'node_modules', '__pycache__'}
SCAN_LIMIT = 5000
ENGINE_IDLE_QUIT_SEC = 45      # 작업이 없으면 한글을 닫기까지 기다리는 시간
TEMP_PREFIX = '~hwpconv_'
BAD_NAME_CHARS = '\\/:*?"<>|'


def is_mock():
    return os.environ.get('HWPCONV_MOCK') == '1' or sys.platform != 'win32'


# ---------------------------------------------------------------- 파일 탐색

def _is_temp_name(name):
    return name.startswith('~$') or name.startswith('.~') or name.startswith(TEMP_PREFIX)


def clean_folder_name(name):
    name = ''.join('_' if c in BAD_NAME_CHARS else c for c in (name or '')).strip().strip('.')
    return name


def scan_paths(paths, recursive=True, include_hwpx=False, exclude_dir=None, limit=SCAN_LIMIT):
    """끌어다 놓은 파일·폴더 목록에서 변환할 한글 문서를 찾는다."""
    exts = {'.hwp'} | ({'.hwpx'} if include_hwpx else set())
    exclude_dir = (exclude_dir or '').lower()
    seen, files, missing = set(), [], []
    ignored = 0
    n_dirs = 0
    truncated = False

    def add(p):
        key = os.path.normcase(os.path.abspath(p))
        if key in seen:
            return
        seen.add(key)
        files.append(os.path.abspath(p))

    def want(name):
        return os.path.splitext(name)[1].lower() in exts and not _is_temp_name(name)

    for raw in paths or []:
        if len(files) >= limit:
            truncated = True
            break
        p = str(raw).strip().strip('"')
        if not p:
            continue
        if os.path.isfile(p):
            if want(os.path.basename(p)):
                add(p)
            else:
                ignored += 1
        elif os.path.isdir(p):
            n_dirs += 1
            if recursive:
                for root, dirs, names in os.walk(p):
                    dirs[:] = sorted(
                        d for d in dirs
                        if d.lower() not in SKIP_DIR_NAMES and not d.startswith('.')
                        and not (exclude_dir and d.lower() == exclude_dir)
                    )
                    for n in sorted(names):
                        if want(n):
                            add(os.path.join(root, n))
                            if len(files) >= limit:
                                truncated = True
                                break
                    if truncated:
                        break
            else:
                try:
                    for n in sorted(os.listdir(p)):
                        fp = os.path.join(p, n)
                        if os.path.isfile(fp) and want(n):
                            add(fp)
                except OSError:
                    missing.append(p)
        else:
            missing.append(p)

    folders = {}
    out = []
    for f in files:
        folder = os.path.dirname(f)
        folders[folder] = folders.get(folder, 0) + 1
        try:
            size = os.path.getsize(f)
        except OSError:
            size = 0
        out.append({'path': f, 'name': os.path.basename(f), 'folder': folder, 'size': size})
    return {
        'files': out,
        'folders': [{'folder': k, 'count': v} for k, v in folders.items()],
        'total': len(out),
        'ignored': ignored,
        'dirs': n_dirs,
        'missing': missing,
        'truncated': truncated,
        'limit': limit,
    }


def plan_output(src, fmt, opts):
    folder = os.path.dirname(src)
    if opts.get('save_mode') == 'sub':
        sub = clean_folder_name(opts.get('subfolder'))
        if sub:
            folder = os.path.join(folder, sub)
    stem = os.path.splitext(os.path.basename(src))[0]
    return os.path.join(folder, stem + FORMATS[fmt]['ext'])


def resolve_conflict(dst, policy):
    """(최종 경로, 처리방식) - 건너뛸 때는 (None, 'skip')."""
    if not os.path.exists(dst):
        return dst, None
    if policy == 'overwrite':
        return dst, 'overwrite'
    if policy == 'rename':
        base, ext = os.path.splitext(dst)
        i = 1
        while os.path.exists('%s (%d)%s' % (base, i, ext)):
            i += 1
        return '%s (%d)%s' % (base, i, ext), 'rename'
    return None, 'skip'


# ---------------------------------------------------------------- 엔진

class EngineError(Exception):
    pass


class HwpComEngine:
    """한글 자동화(HWPFrame.HwpObject)로 변환하는 엔진. 작업 스레드 안에서만 사용한다."""
    name = '한글'

    def __init__(self, hide=True):
        self.hide = hide
        self.hwp = None
        self.security_ok = None
        self._co = False

    def start(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self._co = True
        try:
            self.hwp = win32com.client.DispatchEx('HWPFrame.HwpObject')
        except Exception as e:
            raise EngineError('한글을 실행하지 못했습니다. 한컴오피스 한글이 설치되어 있는지 확인하세요. (%s)' % e)
        try:
            self.security_ok = bool(self.hwp.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModule'))
        except Exception:
            self.security_ok = False
        try:
            self.hwp.XHwpWindows.Item(0).Visible = not self.hide
        except Exception:
            pass

    def alive(self):
        if self.hwp is None:
            return False
        try:
            self.hwp.XHwpDocuments.Count
            return True
        except Exception:
            return False

    def convert(self, src, dst, fmt):
        hwp = self.hwp
        in_fmt = 'HWPX' if src.lower().endswith('.hwpx') else 'HWP'
        opened = hwp.Open(src, in_fmt, 'forceopen:true;suspendpassword:true;versionwarning:false;lock:false')
        if not opened:
            raise EngineError('문서를 열지 못했습니다 (암호가 걸렸거나 손상된 문서일 수 있음)')
        try:
            ok = hwp.SaveAs(dst, FORMATS[fmt]['hwp_format'])
        finally:
            try:
                hwp.Clear(1)  # 1 = 저장하지 않고 닫기 (원본은 절대 건드리지 않음)
            except Exception:
                pass
        if not ok:
            raise EngineError('%s 저장에 실패했습니다 (배포용 문서이거나 저장이 제한된 문서일 수 있음)'
                              % FORMATS[fmt]['label'])

    def stop(self):
        if self.hwp is not None:
            try:
                self.hwp.Clear(1)
            except Exception:
                pass
            try:
                self.hwp.Quit()
            except Exception:
                pass
            self.hwp = None
        if self._co:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._co = False


class MockEngine:
    """한글이 없는 환경에서 화면·흐름을 시험하기 위한 모의 엔진."""
    name = '모의'

    def __init__(self, hide=True):
        self.security_ok = True

    def start(self):
        time.sleep(0.2)

    def alive(self):
        return True

    def convert(self, src, dst, fmt):
        time.sleep(float(os.environ.get('HWPCONV_MOCK_DELAY', '0.15')))
        if 'fail' in os.path.basename(src).lower() or '실패' in os.path.basename(src):
            raise EngineError('문서를 열지 못했습니다 (암호가 걸렸거나 손상된 문서일 수 있음)')
        with open(dst, 'wb') as f:
            f.write(b'%PDF-1.4 mock\n' if fmt == 'pdf' else b'PK mock hwpx\n')

    def stop(self):
        pass


def make_engine(settings):
    if is_mock():
        return MockEngine()
    return HwpComEngine(hide=settings.get('hide_hwp', True))


def check_environment():
    info = {'platform': sys.platform, 'mock': is_mock(), 'pywin32': False,
            'hwp_registered': False, 'security_dll': ''}
    if is_mock():
        info.update(pywin32=True, hwp_registered=True)
        return info
    try:
        import win32com.client  # noqa: F401
        info['pywin32'] = True
    except Exception:
        pass
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, 'HWPFrame.HwpObject').Close()
        info['hwp_registered'] = True
    except Exception:
        pass
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\HNC\HwpAutomation\Modules') as k:
            info['security_dll'] = winreg.QueryValueEx(k, 'FilePathCheckerModule')[0]
    except Exception:
        pass
    return info


def register_security_dll(path):
    """한글 보안 모듈 DLL 경로를 레지스트리(HKCU)에 등록한다."""
    path = (path or '').strip().strip('"')
    if not path.lower().endswith('.dll') or not os.path.isfile(path):
        raise EngineError('DLL 파일을 찾을 수 없습니다: %s' % path)
    if is_mock():
        return path
    import winreg
    key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, r'Software\HNC\HwpAutomation\Modules')
    try:
        winreg.SetValueEx(key, 'FilePathCheckerModule', 0, winreg.REG_SZ, path)
    finally:
        winreg.CloseKey(key)
    return path


# ---------------------------------------------------------------- 작업 큐

ACTIVE = ('queued', 'running')


class JobManager:
    def __init__(self, get_settings, log_dir):
        self._get_settings = get_settings
        self._log_dir = log_dir
        self._lock = threading.RLock()
        self._log_lock = threading.Lock()
        self._items = []
        self._by_id = {}
        self._rev = 0
        self._epoch = 1
        self._seq = 0
        self._q = queue.Queue()
        self._engine = None
        self.engine_state = 'idle'     # idle | starting | ready | error
        self.engine_msg = ''
        self.security_ok = None
        self._thread = threading.Thread(target=self._worker, name='hwp-worker', daemon=True)
        self._thread.start()

    # ---- 상태
    def _touch(self, item, **kw):
        with self._lock:
            item.update(kw)
            self._rev += 1
            item['rev'] = self._rev

    def _public(self, it):
        return {k: it[k] for k in ('id', 'src', 'name', 'folder', 'fmt', 'status', 'msg', 'dst', 'rev', 'secs')}

    def state(self, since_rev=0, epoch=0):
        with self._lock:
            full = epoch != self._epoch
            items = [self._public(i) for i in self._items if full or i['rev'] > since_rev]
            counts = {'queued': 0, 'running': 0, 'done': 0, 'skipped': 0, 'error': 0, 'canceled': 0}
            current = None
            for i in self._items:
                counts[i['status']] = counts.get(i['status'], 0) + 1
                if i['status'] == 'running':
                    current = {'name': i['name'], 'fmt': i['fmt'], 'since': i.get('started', 0)}
            return {
                'epoch': self._epoch, 'rev': self._rev, 'full': full, 'items': items,
                'counts': counts, 'total': len(self._items), 'current': current,
                'engine': {'state': self.engine_state, 'msg': self.engine_msg, 'security_ok': self.security_ok},
                'now': time.time(),
            }

    # ---- 명령
    def add(self, paths, formats, opts):
        formats = [f for f in formats if f in FORMATS]
        if not formats:
            raise ValueError('변환 형식을 고르세요')
        s = self._get_settings()
        batch_opts = {
            'conflict': opts.get('conflict') or s['conflict'],
            'save_mode': opts.get('save_mode') or s['save_mode'],
            'subfolder': opts.get('subfolder') if opts.get('subfolder') is not None else s['subfolder'],
        }
        added = 0
        with self._lock:
            for p in paths:
                for fmt in formats:
                    self._seq += 1
                    item = {
                        'id': self._seq, 'src': p, 'name': os.path.basename(p), 'folder': os.path.dirname(p),
                        'fmt': fmt, 'status': 'queued', 'msg': '', 'dst': '', 'secs': None,
                        'opts': batch_opts, 'rev': 0,
                    }
                    self._items.append(item)
                    self._by_id[item['id']] = item
                    if fmt == 'hwpx' and p.lower().endswith('.hwpx'):
                        self._touch(item, status='skipped', msg='이미 HWPX 문서입니다')
                        continue
                    self._touch(item)
                    self._q.put(item['id'])
                    added += 1
        return added

    def cancel(self):
        n = 0
        with self._lock:
            for it in self._items:
                if it['status'] == 'queued':
                    self._touch(it, status='canceled', msg='중지됨')
                    n += 1
        return n

    def retry_failed(self):
        n = 0
        with self._lock:
            for it in self._items:
                if it['status'] in ('error', 'canceled'):
                    self._touch(it, status='queued', msg='', secs=None)
                    self._q.put(it['id'])
                    n += 1
        return n

    def clear_finished(self):
        with self._lock:
            keep = [i for i in self._items if i['status'] in ACTIVE or i['status'] == 'error']
            removed = len(self._items) - len(keep)
            self._items = keep
            self._by_id = {i['id']: i for i in keep}
            self._epoch += 1
        return removed

    def shutdown(self):
        self.cancel()
        self._q.put(None)

    # ---- 작업 스레드
    def _start_engine(self):
        self.engine_state, self.engine_msg = 'starting', '한글을 실행하는 중'
        self._rev_bump()
        eng = make_engine(self._get_settings())
        eng.start()
        self._engine = eng
        self.security_ok = eng.security_ok
        self.engine_state, self.engine_msg = 'ready', ''
        self._rev_bump()

    def _stop_engine(self):
        if self._engine is not None:
            try:
                self._engine.stop()
            except Exception:
                pass
            self._engine = None
        self.engine_state, self.engine_msg = 'idle', ''
        self._rev_bump()

    def _rev_bump(self):
        with self._lock:
            self._rev += 1

    def _worker(self):
        while True:
            try:
                item_id = self._q.get(timeout=ENGINE_IDLE_QUIT_SEC)
            except queue.Empty:
                if self._engine is not None:
                    self._stop_engine()
                continue
            if item_id is None:
                self._stop_engine()
                return
            item = self._by_id.get(item_id)
            if not item or item['status'] != 'queued':
                continue
            if self._engine is None:
                try:
                    self._start_engine()
                except Exception as e:
                    self._engine = None
                    self.engine_state = 'error'
                    self.engine_msg = str(e)
                    with self._lock:
                        for it in self._items:
                            if it['status'] == 'queued':
                                self._touch(it, status='error', msg=str(e))
                                self._log(it, '실패')
                    continue
            try:
                self._process(item)
            except Exception as e:  # 예상하지 못한 오류도 목록에 남긴다
                self._touch(item, status='error', msg='오류: %s' % e)
                self._log(item, '실패')
                traceback.print_exc()

    def _process(self, item):
        o = item['opts']
        src, fmt = item['src'], item['fmt']
        if not os.path.isfile(src):
            self._touch(item, status='error', msg='원본 파일을 찾을 수 없습니다')
            self._log(item, '실패')
            return
        planned = plan_output(src, fmt, o)
        try:
            os.makedirs(os.path.dirname(planned), exist_ok=True)
        except OSError as e:
            self._touch(item, status='error', msg='저장 폴더를 만들 수 없습니다: %s' % e)
            self._log(item, '실패')
            return
        dst, how = resolve_conflict(planned, o['conflict'])
        if dst is None:
            self._touch(item, status='skipped', msg='같은 이름의 파일이 있어 건너뜀', dst=planned)
            self._log(item, '건너뜀')
            return

        self._touch(item, status='running', msg='변환 중', dst=dst, started=time.time())
        t0 = time.time()
        ext = FORMATS[fmt]['ext']
        rnd = ''.join(random.choice(string.ascii_lowercase + string.digits) for _ in range(8))
        tmp = os.path.join(os.path.dirname(dst), TEMP_PREFIX + rnd + ext)
        attempt = 0
        while True:
            attempt += 1
            try:
                self._engine.convert(src, tmp, fmt)
                if not os.path.isfile(tmp) or os.path.getsize(tmp) == 0:
                    raise EngineError('결과 파일이 만들어지지 않았습니다')
                try:
                    os.replace(tmp, dst)
                except PermissionError:
                    raise EngineError('같은 이름의 결과 파일이 다른 프로그램에서 열려 있어 저장하지 못했습니다')
                break
            except Exception as e:
                _silent_remove(tmp)
                # 한글이 비정상 종료됐으면 다시 띄워 한 번 더 시도
                if attempt == 1 and self._engine is not None and not self._engine.alive():
                    try:
                        self._stop_engine()
                        self._start_engine()
                        continue
                    except Exception as e2:
                        e = e2
                msg = str(e) if isinstance(e, EngineError) else '변환 오류: %s' % e
                self._touch(item, status='error', msg=msg, secs=round(time.time() - t0, 1))
                self._log(item, '실패')
                return
        secs = round(time.time() - t0, 1)
        note = {'overwrite': ' · 덮어씀', 'rename': ' · 새 이름으로 저장'}.get(how, '')
        self._touch(item, status='done', msg='완료' + note, secs=secs)
        self._log(item, '완료')

    # ---- 기록
    def _log(self, item, result):
        try:
            os.makedirs(self._log_dir, exist_ok=True)
            now = datetime.datetime.now()
            path = os.path.join(self._log_dir, '변환기록_%s.csv' % now.strftime('%Y-%m'))
            new = not os.path.exists(path)
            with self._log_lock:
                with open(path, 'a', newline='', encoding='utf-8-sig' if new else 'utf-8') as f:
                    w = csv.writer(f)
                    if new:
                        w.writerow(['일시', '결과', '형식', '원본', '결과 파일', '메시지', '소요(초)'])
                    w.writerow([now.strftime('%Y-%m-%d %H:%M:%S'), result, FORMATS[item['fmt']]['label'],
                                item['src'], item.get('dst') or '', item.get('msg') or '',
                                item.get('secs') if item.get('secs') is not None else ''])
        except Exception:
            pass


def _silent_remove(p):
    try:
        if os.path.exists(p):
            os.remove(p)
    except OSError:
        pass
