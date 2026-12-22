# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 - 변환 엔진(한글 COM)과 작업 큐.

한글(한컴오피스)이 설치된 윈도우 PC에서 HWPFrame.HwpObject 자동화로
HWP 문서를 PDF·HWPX·DOCX·TXT로 저장한다. 결과는 원본과 같은 폴더(또는
원본 폴더 안의 하위 폴더)에 파일 이름 규칙대로 저장하고, PDF는 필요하면
워터마크·인쇄/복사 제한·폴더별 합본까지 처리한다.
"""
import os
import re
import io
import sys
import csv
import time
import queue
import random
import shutil
import string
import tempfile
import datetime
import threading
import traceback
import subprocess

import pdfops
import docxfix

APP_VERSION = '1.4.0'

FORMATS = {
    'pdf': {'label': 'PDF', 'ext': '.pdf', 'save': ['PDF']},
    'hwp': {'label': 'HWP', 'ext': '.hwp', 'save': ['HWP']},
    'hwpx': {'label': 'HWPX', 'ext': '.hwpx', 'save': ['HWPX']},
    'docx': {'label': 'DOCX', 'ext': '.docx', 'save': ['OOXML', 'DOCX']},
    'txt': {'label': 'TXT', 'ext': '.txt', 'save': ['UNICODE', 'TEXT']},
}
FORMAT_ORDER = ['pdf', 'hwp', 'hwpx', 'docx', 'txt']

# 넣을 수 있는 문서 종류 (확장자 → 종류)
INPUT_KINDS = {'.hwp': 'hwp', '.hwpx': 'hwpx', '.doc': 'doc', '.docx': 'docx'}
WORD_KINDS = ('doc', 'docx')


def input_kind(path):
    return INPUT_KINDS.get(os.path.splitext(path)[1].lower(), '')


def applicable(kind, fmt):
    """같은 형식으로의 변환(HWP→HWP, HWPX→HWPX, DOCX→DOCX)은 하지 않는다."""
    return kind != fmt and not (kind == 'doc' and fmt == 'doc')

# 관리번호(SP26-144), 해외 관리번호(25OP0627US), 출원번호(10-2024-0141750)
DEFAULT_CASE_REGEX = (r'(?<![A-Za-z0-9])(?:[A-Z]{1,4}\d{2}-\d{2,4}|\d{2}[A-Z]{2}\d{4}[A-Z]{2,3}'
                      r'|(?:10|20|30|40)-\d{4}-\d{7})(?![0-9])')
DATE_FORMATS = {'YYYYMMDD': '%Y%m%d', 'YYMMDD': '%y%m%d', 'YYYY-MM-DD': '%Y-%m-%d'}

DEFAULT_SETTINGS = {
    # 형식
    'ask_mode': 'ask',              # ask(매번 묻기) | fixed(바로 변환)
    'fixed_formats': ['pdf'],
    'last_formats': ['pdf'],
    # 저장
    'save_mode': 'same',            # same(원본 폴더) | sub(원본 폴더 안 하위 폴더)
    'subfolder': '변환',
    'conflict': 'skip',             # skip | overwrite | rename
    # 파일 이름 규칙
    'name_pattern': '{이름}',
    'date_format': 'YYYYMMDD',
    'case_regex': DEFAULT_CASE_REGEX,
    # PDF 옵션
    'wm_enabled': False,
    'wm_text': '사본',
    'wm_position': 'diagonal',      # diagonal | top-right | bottom
    'wm_opacity': 15,
    'protect_enabled': False,
    'protect_allow_print': False,
    'protect_allow_copy': False,
    'protect_owner_pw': '',
    'verify_pages': True,
    # 합본
    'merge_pdf': False,
    'merge_name': '{폴더}_합본',
    'merge_order': '명세서, 청구범위, 요약서, 도면',
    'merge_bookmarks': True,
    # 감시 폴더
    'watch_enabled': True,
    'watch_interval': 10,
    'watch_folders': [],
    'autostart': False,
    # 기타
    'timeout_sec': 120,             # 0 = 끄기
    'recursive': True,
    'hide_hwp': True,
    'include_hwpx_for_pdf': False,  # HWPX 문서도 변환 대상 (이름은 v1.0과 호환)
    'include_word': True,           # Word(DOC·DOCX) 문서도 변환 대상
    'use_ms_word': True,            # (v1.2 호환용, 쓰지 않음)
    'word_engine': 'hwp',           # Word 문서 변환 프로그램: hwp(한글, 기본 — MS Office 불필요) | auto(MS Word → LibreOffice → 한글)
    'txt_encoding': 'utf-8',        # utf-8 | cp949
    'beep_when_done': True,
    # 업데이트
    'auto_update': 'auto',          # auto(새 버전을 받아 두고 다음 실행 때 적용) | notify(알림만) | off
}

SKIP_DIR_NAMES = {'$recycle.bin', 'system volume information', '.git', 'node_modules', '__pycache__'}
SCAN_LIMIT = 5000
ENGINE_IDLE_QUIT_SEC = 45
TEMP_PREFIX = '~hwpconv_'


def _work_dir():
    """한글이 결과를 쓰는 작업 폴더. 원본 폴더 이름의 #·&·+·괄호 같은 글자가 저장을 방해하지 않도록
    단순한 경로(긴 이름, ~ 없음)를 쓴다."""
    base = os.environ.get('LOCALAPPDATA') or tempfile.gettempdir()
    try:
        base = os.path.realpath(base)
    except OSError:
        pass
    d = os.path.join(base, 'HWPConverter', 'work')
    os.makedirs(d, exist_ok=True)
    return d


def _com_msg(e):
    """pywin32 COM 오류에서 읽을 수 있는 설명만 뽑는다."""
    try:
        args = getattr(e, 'args', ())
        if len(args) >= 3 and isinstance(args[2], tuple) and len(args[2]) >= 3 and args[2][2]:
            return '%s (%s)' % (args[2][2], args[1])
        if len(args) >= 2 and isinstance(args[1], str):
            return args[1]
    except Exception:
        pass
    return str(e)[:160]
BAD_NAME_CHARS = '\\/:*?"<>|'
NO_WINDOW = 0x08000000


def is_mock():
    return os.environ.get('HWPCONV_MOCK') == '1' or sys.platform != 'win32'


# ---------------------------------------------------------------- 파일 탐색

def _is_temp_name(name):
    return name.startswith('~$') or name.startswith('.~') or name.startswith(TEMP_PREFIX)


def clean_folder_name(name):
    return ''.join('_' if c in BAD_NAME_CHARS else c for c in (name or '')).strip().strip('.')


def scan_paths(paths, recursive=True, include_hwpx=False, include_word=False, exclude_dir=None, limit=SCAN_LIMIT):
    """끌어다 놓은 파일·폴더 목록에서 변환할 문서(HWP·HWPX·DOC·DOCX)를 찾는다."""
    exts = {'.hwp'} | ({'.hwpx'} if include_hwpx else set()) | ({'.doc', '.docx'} if include_word else set())
    exclude_dir = (exclude_dir or '').lower()
    seen, files, missing = set(), [], []
    ignored = 0
    n_dirs = 0
    truncated = False

    def add(p):
        key = os.path.normcase(os.path.abspath(p))
        if key not in seen:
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
                    dirs[:] = sorted(d for d in dirs
                                     if d.lower() not in SKIP_DIR_NAMES and not d.startswith('.')
                                     and not (exclude_dir and d.lower() == exclude_dir))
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

    folders, out, kinds = {}, [], {}
    for f in files:
        folder = os.path.dirname(f)
        folders[folder] = folders.get(folder, 0) + 1
        try:
            size = os.path.getsize(f)
        except OSError:
            size = 0
        k = input_kind(f)
        kinds[k] = kinds.get(k, 0) + 1
        out.append({'path': f, 'name': os.path.basename(f), 'folder': folder, 'size': size, 'kind': k})
    return {'files': out, 'folders': [{'folder': k, 'count': v} for k, v in folders.items()],
            'total': len(out), 'kinds': kinds, 'ignored': ignored, 'dirs': n_dirs, 'missing': missing,
            'truncated': truncated, 'limit': limit}


# ---------------------------------------------------------------- 파일 이름 규칙

TOKENS = {'{이름}': 'name', '{name}': 'name', '{날짜}': 'date', '{date}': 'date',
          '{사건번호}': 'case', '{case}': 'case', '{폴더}': 'folder', '{folder}': 'folder'}


def _compile_case(regex):
    try:
        return re.compile(regex or DEFAULT_CASE_REGEX)
    except re.error:
        return re.compile(DEFAULT_CASE_REGEX)


def detect_case_no(path, regex=None):
    """파일 이름 → 상위 폴더 이름 순으로 사건(관리)번호를 찾는다."""
    rx = _compile_case(regex)
    p = os.path.abspath(path)
    parts = [os.path.splitext(os.path.basename(p))[0]]
    d = os.path.dirname(p)
    for _ in range(6):
        parts.append(os.path.basename(d))
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    for part in parts:
        m = rx.search(part or '')
        if m:
            return m.group(0)
    return ''


def _clean(s):
    return ''.join('_' if c in BAD_NAME_CHARS else c for c in s)


def render_name(pattern, src, opts, when=None):
    """이름 규칙을 적용한 파일 이름(확장자 제외)."""
    stem = os.path.splitext(os.path.basename(src))[0]
    folder = os.path.basename(os.path.dirname(os.path.abspath(src)))
    when = datetime.datetime.fromtimestamp(when or time.time())
    values = {
        'date': when.strftime(DATE_FORMATS.get(opts.get('date_format'), '%Y%m%d')),
        'case': detect_case_no(src, opts.get('case_regex')),
    }
    # 원래 이름(또는 폴더 이름)에 이미 사건번호가 들어 있으면 두 번 붙이지 않는다
    if values['case']:
        uses = lambda keys: any(k in (pattern or '{이름}') for k in keys)
        if (uses(('{이름}', '{name}')) and values['case'] in stem) or \
                (uses(('{폴더}', '{folder}')) and values['case'] in folder):
            values['case'] = ''
    keep = {'name': '\x01', 'folder': '\x02'}  # 원래 이름은 손대지 않고 끝에 넣는다
    out = pattern or '{이름}'
    for tok, key in TOKENS.items():
        out = out.replace(tok, keep[key] if key in keep else values[key])
    out = _clean(out)
    out = re.sub(r'([ _\-])[ _\-]+', r'\1', out)  # 빈 항목 때문에 생긴 구분자 겹침 정리
    out = out.strip(' _-.')
    out = out.replace('\x01', _clean(stem)).replace('\x02', _clean(folder)).strip()
    return out or stem


def fill_tokens(text, src, opts, when=None):
    """워터마크 문구처럼 파일 이름이 아닌 글에 {날짜}·{사건번호}·{이름}·{폴더}를 채운다."""
    when = datetime.datetime.fromtimestamp(when or time.time())
    values = {
        'name': os.path.splitext(os.path.basename(src))[0],
        'folder': os.path.basename(os.path.dirname(os.path.abspath(src))),
        'date': when.strftime(DATE_FORMATS.get(opts.get('date_format'), '%Y%m%d')),
        'case': detect_case_no(src, opts.get('case_regex')),
    }
    out = text or ''
    for tok, key in TOKENS.items():
        out = out.replace(tok, values[key])
    return re.sub(r'\s{2,}', ' ', out).strip()


def plan_output(src, fmt, opts):
    folder = os.path.dirname(src)
    if opts.get('save_mode') == 'sub':
        sub = clean_folder_name(opts.get('subfolder'))
        if sub:
            folder = os.path.join(folder, sub)
    stem = render_name(opts.get('name_pattern'), src, opts, opts.get('when'))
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


def _natural(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', s)]


def merge_sort_key(src, keywords):
    stem = os.path.splitext(os.path.basename(src))[0]
    idx = next((i for i, k in enumerate(keywords) if k and k in stem), len(keywords))
    return (idx, _natural(stem))


# ---------------------------------------------------------------- 텍스트 저장

def _write_text(path, text, encoding):
    if encoding == 'cp949':
        with open(path, 'w', encoding='cp949', errors='replace', newline='') as f:
            f.write(text)
    else:
        with open(path, 'w', encoding='utf-8-sig', newline='') as f:
            f.write(text)


def _reencode_text_file(path, encoding):
    raw = open(path, 'rb').read()
    if raw.startswith(b'\xff\xfe') or raw.startswith(b'\xfe\xff'):
        text = raw.decode('utf-16')
    elif raw.startswith(b'\xef\xbb\xbf'):
        text = raw[3:].decode('utf-8', errors='replace')
    else:
        try:
            text = raw.decode('utf-8')
        except UnicodeDecodeError:
            text = raw.decode('cp949', errors='replace')
    _write_text(path, text, encoding)


# ---------------------------------------------------------------- 엔진

class EngineError(Exception):
    pass


def _wait_file(path, timeout):
    """저장 명령이 끝난 뒤 파일이 늦게 써지는 경우가 있어 크기가 멈출 때까지 잠시 기다린다."""
    deadline = time.time() + timeout
    last = -1
    while True:
        size = os.path.getsize(path) if os.path.isfile(path) else -1
        if size > 0 and size == last:
            return True
        last = size
        if time.time() >= deadline:
            return size > 0
        time.sleep(0.3)


def _hwp_pids():
    if sys.platform != 'win32':
        return set()
    try:
        out = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq Hwp.exe', '/FO', 'CSV', '/NH'],
                             capture_output=True, text=True, creationflags=NO_WINDOW, timeout=15)
        pids = set()
        for row in csv.reader(io.StringIO(out.stdout)):
            if len(row) >= 2 and row[0].strip().lower() == 'hwp.exe' and row[1].strip().isdigit():
                pids.add(int(row[1]))
        return pids
    except Exception:
        return set()


class HwpComEngine:
    """한글 자동화(HWPFrame.HwpObject)로 변환하는 엔진. 작업 스레드 안에서만 사용한다."""
    name = '한글'

    def __init__(self, hide=True):
        self.hide = hide
        self.hwp = None
        self.security_ok = None
        self.pids = set()
        self.last_attempts = []
        self._co = False

    def start(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self._co = True
        before = _hwp_pids()
        try:
            self.hwp = win32com.client.DispatchEx('HWPFrame.HwpObject')
        except Exception as e:
            raise EngineError('한글을 실행하지 못했습니다. 한컴오피스 한글이 설치되어 있는지 확인하세요. (%s)' % e)
        # 이 앱이 띄운 한글 프로세스 하나만 기억한다 (멈췄을 때 이것만 종료)
        new = _hwp_pids() - before
        self.pids = new if len(new) == 1 else set()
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

    def kill(self):
        if not self.pids:
            return False
        for pid in self.pids:
            try:
                subprocess.run(['taskkill', '/F', '/T', '/PID', str(pid)], capture_output=True,
                               creationflags=NO_WINDOW, timeout=15)
            except Exception:
                pass
        return True

    OPEN_FORMATS = {'hwp': ['HWP'], 'hwpx': ['HWPX'], 'doc': ['MSWORD', ''], 'docx': ['OOXML', 'MSWORD', '']}

    def convert(self, src, dst, fmt, txt_encoding='utf-8'):
        kind = input_kind(src) or 'hwp'
        fixed, note = (None, '')
        if kind == 'docx':  # 한글은 Word의 큰 머리말(레터헤드)을 잘라 먹으므로 고친 사본으로 연다
            fixed, note = docxfix.prepare_for_hwp(src, _work_dir())
        try:
            info = self._convert(fixed or src, dst, fmt, txt_encoding, kind)
        finally:
            _silent_remove(fixed)
        if note:
            info.setdefault('notes', []).append(note)
        return info

    def _convert(self, src, dst, fmt, txt_encoding, kind):
        hwp = self.hwp
        opened, tries = False, []
        for f in self.OPEN_FORMATS.get(kind, ['']):
            try:
                opened = bool(hwp.Open(src, f, 'forceopen:true;suspendpassword:true;versionwarning:false;lock:false'))
                tries.append('Open(%s)=%s' % (f or '자동', opened))
            except Exception as e:
                tries.append('Open(%s) 오류 %s' % (f or '자동', _com_msg(e)))
            if opened:
                break
        if not opened:
            if kind in WORD_KINDS:
                raise EngineError('한글이 Word 문서를 열지 못했습니다 — 시도: %s' % ' / '.join(tries))
            raise EngineError('문서를 열지 못했습니다 (암호가 걸렸거나 손상된 문서일 수 있음)')
        pages = None
        try:
            pages = int(hwp.PageCount)
        except Exception:
            pass
        try:
            ok = self._save_txt(dst, txt_encoding) if fmt == 'txt' else self._save_as(dst, fmt)
        finally:
            try:
                hwp.Clear(1)  # 1 = 저장하지 않고 닫기 (원본은 절대 건드리지 않음)
            except Exception:
                pass
        if not ok:
            tried = ' / '.join(self.last_attempts) or '기록 없음'
            print('[저장 실패] %s → %s | %s' % (src, FORMATS[fmt]['label'], tried), file=sys.stderr, flush=True)
            raise EngineError('%s 저장에 실패했습니다 — 시도: %s' % (FORMATS[fmt]['label'], tried))
        if fmt == 'docx':
            with open(dst, 'rb') as f:
                if f.read(2) != b'PK':
                    raise EngineError('DOCX로 저장하지 못했습니다 (이 한글 버전이 워드 저장을 지원하지 않을 수 있음)')
        return {'pages': pages}

    def _save_as(self, dst, fmt):
        """여러 방법으로 저장을 시도하고, 각 시도의 결과를 self.last_attempts에 남긴다."""
        hwp = self.hwp
        self.last_attempts = []
        for f in FORMATS[fmt]['save']:
            ok = False
            try:
                ok = bool(hwp.SaveAs(dst, f, ''))
                self.last_attempts.append('SaveAs(%s)=%s' % (f, ok))
            except Exception as e:
                self.last_attempts.append('SaveAs(%s) 오류 %s' % (f, _com_msg(e)))
            if _wait_file(dst, 20 if ok else 1.5):
                return True
        if fmt == 'pdf':  # 한글 메뉴의 'PDF로 저장하기'와 같은 동작으로 한 번 더
            for action in ('FileSaveAsPdf', 'FileSaveAs_S'):
                ok = False
                try:
                    pset = hwp.HParameterSet.HFileOpenSave
                    hwp.HAction.GetDefault(action, pset.HSet)
                    pset.FileName = dst
                    pset.Format = 'PDF'
                    pset.Attributes = 0
                    ok = bool(hwp.HAction.Execute(action, pset.HSet))
                    self.last_attempts.append('%s=%s' % (action, ok))
                except Exception as e:
                    self.last_attempts.append('%s 오류 %s' % (action, _com_msg(e)))
                if _wait_file(dst, 20 if ok else 1.5):
                    return True
        return False

    def _save_txt(self, dst, encoding):
        self.last_attempts = []
        try:
            text = self.hwp.GetTextFile('UNICODE', '')
        except Exception as e:
            text = None
            self.last_attempts.append('GetTextFile 오류 %s' % _com_msg(e))
        if isinstance(text, str):
            _write_text(dst, text, encoding)
            return True
        if self._save_as(dst, 'txt'):
            _reencode_text_file(dst, encoding)
            return True
        return False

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
    """한글이 없는 환경에서 화면·흐름을 시험하기 위한 모의 엔진.
    파일 이름에 fail/실패가 있으면 실패, hang/멈춤이 있으면 응답 없음을 흉내낸다."""
    name = '모의'

    def __init__(self, hide=True):
        self.security_ok = True
        self._killed = False

    def start(self):
        time.sleep(0.2)
        self._killed = False

    def alive(self):
        return not self._killed

    def kill(self):
        self._killed = True
        return True

    def convert(self, src, dst, fmt, txt_encoding='utf-8'):
        time.sleep(float(os.environ.get('HWPCONV_MOCK_DELAY', '0.15')))
        base = os.path.basename(src).lower()
        if 'hang' in base or '멈춤' in base:
            t0 = time.time()
            while not self._killed and time.time() - t0 < 600:
                time.sleep(0.1)
            raise EngineError('RPC 서버를 사용할 수 없습니다')
        if self.name == '모의 Word' and os.environ.get('HWPCONV_MOCK_WORDFAIL') == '1':
            time.sleep(0.3)
            raise EngineError('Word가 PDF로 저장하지 못했습니다: 원격 프로시저를 호출하지 못했습니다. (-2147023170)')
        if 'fail' in base or '실패' in base:
            raise EngineError('문서를 열지 못했습니다 (암호가 걸렸거나 손상된 문서일 수 있음)')
        notes = []
        if self.name == '모의 한글' and input_kind(src) == 'docx':
            fixed, note = docxfix.prepare_for_hwp(src, _work_dir())
            _silent_remove(fixed)
            if note:
                notes.append(note)
        pages = 2 + len(base) % 4
        if fmt == 'pdf':
            _mock_pdf(dst, pages - (1 if '누락' in base else 0), os.path.basename(src))
        elif fmt == 'txt':
            _write_text(dst, '모의 텍스트: %s\r\n' % os.path.basename(src), txt_encoding)
        else:
            with open(dst, 'wb') as f:
                f.write(b'PK mock ' + fmt.encode())
        return {'pages': pages, 'notes': notes}

    def stop(self):
        pass


def _mock_pdf(path, pages, title):
    try:
        from reportlab.pdfgen import canvas
        c = canvas.Canvas(path, pagesize=(595, 842))
        for i in range(pages):
            c.setFont('Helvetica', 14)
            c.drawString(60, 780, 'MOCK %s  page %d/%d' % (title.encode('ascii', 'replace').decode(), i + 1, pages))
            c.rect(60, 100, 475, 640)
            c.showPage()
        c.save()
    except Exception:
        with open(path, 'wb') as f:
            f.write(b'%PDF-1.4 mock\n')


def _pids(image):
    if sys.platform != 'win32':
        return set()
    try:
        out = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq %s' % image, '/FO', 'CSV', '/NH'],
                             capture_output=True, text=True, creationflags=NO_WINDOW, timeout=15)
        return {int(r[1]) for r in csv.reader(io.StringIO(out.stdout))
                if len(r) >= 2 and r[0].strip().lower() == image.lower() and r[1].strip().isdigit()}
    except Exception:
        return set()


class WordComEngine:
    """MS Word 자동화(Word.Application)로 Word 문서를 PDF·DOCX·TXT로 저장한다. 원본은 읽기 전용으로 연다."""
    name = 'Word'
    WD_PDF, WD_DOCX, WD_UNICODE_TEXT, WD_STAT_PAGES = 17, 16, 7, 2

    def __init__(self):
        self.app = None
        self.security_ok = True
        self.pids = set()
        self._co = False

    def start(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self._co = True
        before = _pids('WINWORD.EXE')
        try:
            self.app = win32com.client.DispatchEx('Word.Application')
        except Exception as e:
            raise EngineError('MS Word를 실행하지 못했습니다 (%s)' % _com_msg(e))
        new = _pids('WINWORD.EXE') - before
        self.pids = new if len(new) == 1 else set()
        for attr, val in (('Visible', False), ('DisplayAlerts', 0), ('ScreenUpdating', False)):
            try:
                setattr(self.app, attr, val)
            except Exception:
                pass

    def alive(self):
        try:
            self.app.Documents.Count
            return True
        except Exception:
            return False

    def kill(self):
        if not self.pids:
            return False
        for pid in self.pids:
            try:
                subprocess.run(['taskkill', '/F', '/T', '/PID', str(pid)], capture_output=True,
                               creationflags=NO_WINDOW, timeout=15)
            except Exception:
                pass
        return True

    def convert(self, src, dst, fmt, txt_encoding='utf-8'):
        try:
            # 암호가 걸린 문서는 암호 입력 창 대신 오류가 나도록 가짜 암호를 넘긴다
            doc = self.app.Documents.Open(FileName=src, ConfirmConversions=False, ReadOnly=True,
                                          AddToRecentFiles=False, PasswordDocument='~no~password~',
                                          Visible=False, NoEncodingDialog=True)
        except Exception as e:
            raise EngineError('Word가 문서를 열지 못했습니다 (암호가 걸렸거나 손상된 문서일 수 있음): %s' % _com_msg(e))
        pages = None
        try:
            pages = int(doc.ComputeStatistics(self.WD_STAT_PAGES))
        except Exception:
            pass
        try:
            if fmt == 'pdf':
                doc.ExportAsFixedFormat(OutputFileName=dst, ExportFormat=self.WD_PDF, OpenAfterExport=False,
                                        OptimizeFor=0, CreateBookmarks=1, DocStructureTags=True)
            elif fmt == 'docx':
                doc.SaveAs2(FileName=dst, FileFormat=self.WD_DOCX)
            elif fmt == 'txt':
                doc.SaveAs2(FileName=dst, FileFormat=self.WD_UNICODE_TEXT)
            else:
                raise EngineError('Word로는 %s 형식을 만들 수 없습니다' % FORMATS[fmt]['label'])
        except EngineError:
            raise
        except Exception as e:
            raise EngineError('Word가 %s로 저장하지 못했습니다: %s' % (FORMATS[fmt]['label'], _com_msg(e)))
        finally:
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
        if not _wait_file(dst, 20):
            raise EngineError('Word가 %s 파일을 만들지 못했습니다' % FORMATS[fmt]['label'])
        if fmt == 'txt':
            _reencode_text_file(dst, txt_encoding)
        return {'pages': pages}

    def stop(self):
        if self.app is not None:
            try:
                self.app.Quit(SaveChanges=0)
            except Exception:
                pass
            self.app = None
        if self._co:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._co = False


_LO = None


def lo_path():
    """LibreOffice(soffice) 실행 파일 경로. 없으면 ''."""
    global _LO
    if _LO is None:
        cands = [os.environ.get('HWPCONV_SOFFICE') or '']
        for env in ('ProgramFiles', 'ProgramW6432', 'ProgramFiles(x86)'):
            if os.environ.get(env):
                cands.append(os.path.join(os.environ[env], 'LibreOffice', 'program', 'soffice.exe'))
        cands += [shutil.which('soffice') or '', shutil.which('libreoffice') or '']
        _LO = next((c for c in cands if c and os.path.isfile(c)), '')
    return _LO


class LibreOfficeEngine:
    """MS Word가 없을 때 Word 문서를 PDF·DOCX·TXT로 만드는 엔진. 머리말이 길면 Word처럼 본문을 민다."""
    name = 'LibreOffice'
    FILTERS = {'pdf': 'pdf:writer_pdf_Export', 'docx': 'docx:MS Word 2007 XML', 'txt': 'txt:Text (encoded):UTF8'}

    def __init__(self):
        self.exe = lo_path()
        self.proc = None
        self.security_ok = True
        self.pids = set()
        self.profile = os.path.join(os.path.dirname(_work_dir()), 'lo-profile')

    def start(self):
        if not self.exe:
            raise EngineError('LibreOffice를 찾지 못했습니다')
        os.makedirs(self.profile, exist_ok=True)

    def alive(self):
        return True

    def kill(self):
        if self.proc is not None and self.proc.poll() is None:
            self.proc.kill()
            return True
        return False

    def convert(self, src, dst, fmt, txt_encoding='utf-8'):
        if fmt not in self.FILTERS:
            raise EngineError('LibreOffice로는 %s 형식을 만들 수 없습니다' % FORMATS[fmt]['label'])
        out = tempfile.mkdtemp(prefix='lo_', dir=_work_dir())
        try:
            tmp_src = os.path.join(out, 'src' + os.path.splitext(src)[1].lower())
            shutil.copyfile(src, tmp_src)  # 출력 이름이 원본 이름을 따르므로 단순한 이름의 사본으로 변환
            import pathlib
            cmd = [self.exe, '-env:UserInstallation=' + pathlib.Path(self.profile).as_uri(), '--headless',
                   '--norestore', '--nolockcheck', '--nodefault', '--nofirststartwizard',
                   '--convert-to', self.FILTERS[fmt], '--outdir', out, tmp_src]
            self.proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                         creationflags=NO_WINDOW if sys.platform == 'win32' else 0)
            _, err = self.proc.communicate()
            result = os.path.join(out, 'src' + FORMATS[fmt]['ext'])
            if not os.path.isfile(result) or os.path.getsize(result) == 0:
                msg = (err or b'').decode('utf-8', 'replace').strip()[-160:]
                raise EngineError('LibreOffice가 %s 파일을 만들지 못했습니다%s' % (FORMATS[fmt]['label'], ': ' + msg if msg else ''))
            shutil.move(result, dst)
            if fmt == 'txt':
                _reencode_text_file(dst, txt_encoding)
        finally:
            self.proc = None
            shutil.rmtree(out, ignore_errors=True)
        return {'pages': None}

    def stop(self):
        self.kill()


def make_engine(settings, kind='hwp'):
    if kind == 'lo':
        return LibreOfficeEngine()
    if is_mock():
        eng = MockEngine()
        eng.name = '모의 Word' if kind == 'word' else '모의 한글'
        return eng
    if kind == 'word':
        return WordComEngine()
    return HwpComEngine(hide=settings.get('hide_hwp', True))


_WORD_OK = None


def word_available():
    """MS Word가 설치되어 있는지 (자동화 등록 여부)."""
    global _WORD_OK
    if is_mock():
        return os.environ.get('HWPCONV_MOCK_NOWORD') != '1'
    if _WORD_OK is None:
        _WORD_OK = _word_exe_ok()
    return _WORD_OK


def _word_exe_ok():
    """Word.Application 등록이 있고, 등록된 WINWORD.EXE가 실제로 있는지 본다
    (Office를 지운 뒤 등록만 남은 PC에서 Word로 보냈다가 실패하는 것을 막는다)."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Word.Application\CLSID') as k:
            clsid = winreg.QueryValue(k, None)
    except Exception:
        return False
    cmd = ''
    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'CLSID\%s\LocalServer32' % clsid, 0,
                                winreg.KEY_READ | view) as k:
                cmd = winreg.QueryValue(k, None) or ''
            if cmd:
                break
        except Exception:
            continue
    if not cmd:
        return True  # 경로를 못 읽으면 등록만 보고 판단
    cmd = cmd.strip()
    exe = cmd[1:cmd.index('"', 1)] if cmd.startswith('"') else re.split(r'\s+[/-]', cmd)[0]
    return os.path.isfile(os.path.expandvars(exe))


def check_environment():
    info = {'platform': sys.platform, 'mock': is_mock(), 'pywin32': False,
            'hwp_registered': False, 'security_dll': '', 'word_registered': word_available(),
            'lo_path': lo_path()}
    info.update(pdfops.status())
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
PUBLIC_KEYS = ('id', 'kind', 'src', 'name', 'folder', 'fmt', 'status', 'msg', 'dst', 'rev', 'secs',
               'pages', 'warn', 'source')


def batch_options(settings, formats, overrides):
    s, o = settings, overrides or {}

    def pick(key, skey):
        return o[key] if key in o and o[key] is not None else s[skey]

    use_wm = bool(pick('wm', 'wm_enabled')) and (s.get('wm_text') or '').strip()
    use_protect = bool(pick('protect', 'protect_enabled'))
    return {
        'conflict': o.get('conflict') or s['conflict'],
        'save_mode': s['save_mode'], 'subfolder': s['subfolder'],
        'name_pattern': s['name_pattern'], 'date_format': s['date_format'], 'case_regex': s['case_regex'],
        'merge': bool(pick('merge', 'merge_pdf')) and 'pdf' in formats,
        'merge_name': s['merge_name'], 'merge_order': s['merge_order'], 'merge_bookmarks': s['merge_bookmarks'],
        'wm': {'text': s['wm_text'].strip(), 'position': s['wm_position'], 'opacity': s['wm_opacity']} if use_wm else None,
        'protect': {'allow_print': s['protect_allow_print'], 'allow_copy': s['protect_allow_copy'],
                    'owner_pw': s['protect_owner_pw']} if use_protect else None,
        'verify_pages': s['verify_pages'], 'txt_encoding': s['txt_encoding'],
        'source': o.get('source') or 'manual',
        'when': time.time(),
    }


class JobManager:
    def __init__(self, get_settings, log_dir):
        self._get_settings = get_settings
        self._log_dir = log_dir
        self._lock = threading.RLock()
        self._log_lock = threading.Lock()
        self._items = []
        self._by_id = {}
        self._batches = {}
        self._rev = 0
        self._epoch = 1
        self._seq = 0
        self._bseq = 0
        self._q = queue.Queue()
        self._engines = {}             # 'hwp' → 한글, 'word' → MS Word
        self._cur_engine = None
        self._word_failed = False
        self._failed_kinds = set()
        self.last_fallback_reason = ''
        self._current = None
        self.engine_state = 'idle'     # idle | starting | ready | error
        self.engine_name = '한글'
        self.engine_msg = ''
        self.security_ok = None
        self._clean_work_dir()
        self._thread = threading.Thread(target=self._worker, name='hwp-worker', daemon=True)
        self._thread.start()
        threading.Thread(target=self._monitor, name='hwp-timeout', daemon=True).start()

    @staticmethod
    def _clean_work_dir():
        try:
            d = _work_dir()
            for n in os.listdir(d):
                p = os.path.join(d, n)
                if os.path.isfile(p) and time.time() - os.path.getmtime(p) > 3600:
                    _silent_remove(p)
        except OSError:
            pass

    # ---- 상태
    def _touch(self, item, **kw):
        with self._lock:
            item.update(kw)
            self._rev += 1
            item['rev'] = self._rev

    def _rev_bump(self):
        with self._lock:
            self._rev += 1

    def state(self, since_rev=0, epoch=0):
        with self._lock:
            full = epoch != self._epoch
            items = [{k: i.get(k) for k in PUBLIC_KEYS} for i in self._items if full or i['rev'] > since_rev]
            counts = {'queued': 0, 'running': 0, 'done': 0, 'skipped': 0, 'error': 0, 'canceled': 0, 'warn': 0}
            current = None
            for i in self._items:
                counts[i['status']] = counts.get(i['status'], 0) + 1
                if i.get('warn'):
                    counts['warn'] += 1
                if i['status'] == 'running':
                    current = {'name': i['name'], 'fmt': i['fmt'], 'since': i.get('started', 0)}
            return {'epoch': self._epoch, 'rev': self._rev, 'full': full, 'items': items, 'counts': counts,
                    'total': len(self._items), 'current': current,
                    'engine': {'state': self.engine_state, 'msg': self.engine_msg, 'security_ok': self.security_ok,
                               'name': self.engine_name, 'running': sorted(self._engines),
                               'word_failed': self._word_failed, 'fallback_reason': self.last_fallback_reason},
                    'now': time.time()}

    # ---- 명령
    def add(self, paths, formats, overrides=None):
        formats = [f for f in FORMAT_ORDER if f in (formats or [])]
        if not formats:
            raise ValueError('변환 형식을 하나 이상 고르세요')
        opts = batch_options(self._get_settings(), formats, overrides)
        added = 0
        with self._lock:
            self._bseq += 1
            batch = {'id': self._bseq, 'opts': opts, 'items': [], 'rev': 1, 'merged_rev': 0,
                     'merge_items': {}, 'merge_out': {}}
            self._batches[batch['id']] = batch
            for p in paths:
                for fmt in formats:
                    if not applicable(input_kind(p), fmt):
                        continue  # 같은 형식으로는 바꾸지 않는다
                    self._seq += 1
                    item = {'id': self._seq, 'kind': 'file', 'batch': batch['id'], 'src': p,
                            'name': os.path.basename(p), 'folder': os.path.dirname(p), 'fmt': fmt,
                            'status': 'queued', 'msg': '', 'dst': '', 'secs': None, 'pages': None,
                            'warn': False, 'source': opts['source'], 'rev': 0}
                    self._items.append(item)
                    self._by_id[item['id']] = item
                    batch['items'].append(item['id'])
                    self._touch(item)
                    self._q.put(item['id'])
                    added += 1
        return {'added': added, 'batch': batch['id']}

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
                if it['status'] in ('error', 'canceled') and it['kind'] == 'file':
                    self._touch(it, status='queued', msg='', secs=None, warn=False)
                    self._q.put(it['id'])
                    b = self._batches.get(it['batch'])
                    if b:
                        b['rev'] += 1
                    n += 1
        return n

    def clear_finished(self):
        with self._lock:
            keep = [i for i in self._items if i['status'] in ACTIVE or i['status'] == 'error']
            removed = len(self._items) - len(keep)
            self._items = keep
            self._by_id = {i['id']: i for i in keep}
            alive = {i['batch'] for i in keep}
            self._batches = {k: v for k, v in self._batches.items() if k in alive}
            self._epoch += 1
        return removed

    def busy(self):
        """대기·변환 중인 작업이 있으면 True (업데이트 재시작 판단용)."""
        with self._lock:
            return any(i['status'] in ('queued', 'running') for i in self._items)

    def shutdown(self):
        self.cancel()
        self._q.put(None)

    # ---- 엔진 (한글·MS Word)
    def _get_engine(self, kind):
        eng = self._engines.get(kind)
        if eng is not None:
            return eng
        label = {'word': 'MS Word', 'lo': 'LibreOffice'}.get(kind, '한글')
        self.engine_state, self.engine_msg, self.engine_name = 'starting', '%s 실행 중' % label, label
        self._rev_bump()
        eng = make_engine(self._get_settings(), kind)
        try:
            eng.start()
        except Exception as e:
            try:
                eng.stop()
            except Exception:
                pass
            self.engine_state, self.engine_msg = 'error', str(e)
            self._rev_bump()
            raise
        self._engines[kind] = eng
        if kind == 'hwp':
            self.security_ok = eng.security_ok
        self.engine_state, self.engine_msg = 'ready', ''
        self._rev_bump()
        return eng

    def _stop_engine(self, kind=None):
        for k in ([kind] if kind else list(self._engines)):
            eng = self._engines.pop(k, None)
            if eng is not None:
                try:
                    eng.stop()
                except Exception:
                    pass
        if not self._engines:
            self.engine_state, self.engine_msg = 'idle', ''
        self._rev_bump()

    def _fallback_engine(self, failed, order):
        """실패한 엔진을 이번 실행 동안 빼고, 순서상 다음 엔진을 띄워 (엔진, 종류)로 돌려준다."""
        if failed == 'word':
            self._word_failed = True
        else:
            self._failed_kinds.add(failed)
        eng = self._engines.get(failed)
        if eng is not None:
            try:
                eng.kill()  # 멈췄을 수 있으므로 이 앱이 띄운 프로세스만 먼저 정리
            except Exception:
                pass
        self._stop_engine(failed)
        rest = order[order.index(failed) + 1:] if failed in order else ['hwp']
        for k in rest:
            try:
                return self._get_engine(k), k
            except Exception:
                if k == 'word':
                    self._word_failed = True
                elif k != 'hwp':
                    self._failed_kinds.add(k)
        return None

    def _engine_order(self, src, fmt):
        """Word 문서의 PDF·DOCX·TXT: MS Word → LibreOffice → 한글. 그 밖에는 한글."""
        s = self._get_settings()
        order = []
        if input_kind(src) in WORD_KINDS and fmt in ('pdf', 'docx', 'txt') and s.get('word_engine') == 'auto':
            if not self._word_failed and word_available():
                order.append('word')
            if 'lo' not in self._failed_kinds and lo_path():
                order.append('lo')
        order.append('hwp')
        return order

    def _monitor(self):
        """시간 제한을 넘긴 문서가 있으면 이 앱이 띄운 한글(또는 Word)만 강제 종료한다."""
        while True:
            time.sleep(1.0)
            it, eng = self._current, self._cur_engine
            if not it or it.get('_killed') or eng is None:
                continue
            limit = int(self._get_settings().get('timeout_sec') or 0)
            if limit > 0 and time.time() - it.get('started', time.time()) > limit:
                if eng.kill():
                    it['_killed'] = limit

    # ---- 작업 스레드
    def _worker(self):
        while True:
            try:
                item_id = self._q.get(timeout=ENGINE_IDLE_QUIT_SEC)
            except queue.Empty:
                if self._engines:
                    self._stop_engine()
                continue
            if item_id is None:
                self._stop_engine()
                return
            item = self._by_id.get(item_id)
            if not item or item['status'] != 'queued':
                continue
            try:
                self._process(item)
            except Exception as e:
                self._touch(item, status='error', msg='오류: %s' % e)
                self._log(item, '실패')
                traceback.print_exc()
            finally:
                self._current = None
                self._cur_engine = None
            try:
                self._after_item(item)
            except Exception:
                traceback.print_exc()

    def _process(self, item):
        b = self._batches.get(item['batch'])
        o = b['opts'] if b else batch_options(self._get_settings(), [item['fmt']], {})
        src, fmt = item['src'], item['fmt']
        if not os.path.isfile(src):
            self._fail(item, '원본 파일을 찾을 수 없습니다')
            return
        planned = plan_output(src, fmt, o)
        try:
            os.makedirs(os.path.dirname(planned), exist_ok=True)
        except OSError as e:
            self._fail(item, '저장 폴더를 만들 수 없습니다: %s' % e)
            return
        dst, how = resolve_conflict(planned, o['conflict'])
        if dst is None:
            self._touch(item, status='skipped', msg='같은 이름의 파일이 있어 건너뜀', dst=planned)
            self._log(item, '건너뜀')
            return

        item.pop('_killed', None)
        self._touch(item, status='running', msg='변환 중', dst=dst, started=time.time())
        self._current = item
        t0 = time.time()
        ext = FORMATS[fmt]['ext']
        rnd = ''.join(random.choice(string.ascii_lowercase + string.digits) for _ in range(8))
        work = _work_dir()
        tmp = os.path.join(work, 'job%d_%s%s' % (item['id'], rnd, ext))
        tmp2 = os.path.join(work, 'job%d_%s_p%s' % (item['id'], rnd, ext))
        notes, warn, pages = [], False, None
        order = self._engine_order(src, fmt)
        eng, ekind, skipped = None, None, []
        for k in order:
            try:
                eng, ekind = self._get_engine(k), k
                break
            except Exception as e:
                if k == 'hwp':
                    self._fail(item, str(e))
                    return
                # 이번 실행 동안은 다음 엔진으로 넘긴다
                if k == 'word':
                    self._word_failed = True
                else:
                    self._failed_kinds.add(k)
                skipped.append({'word': 'MS Word', 'lo': 'LibreOffice'}[k])
        label = {'word': 'MS Word로 변환', 'lo': 'LibreOffice로 변환'}.get(ekind)
        if skipped:
            notes.append('%s를 쓸 수 없어 %s' % ('·'.join(skipped), label or '한글로 변환'))
        elif label:
            notes.append(label)
        elif input_kind(src) in WORD_KINDS:
            notes.append('한글로 변환')
        self._cur_engine = eng
        attempt = 0
        while True:
            attempt += 1
            try:
                info = eng.convert(src, tmp, fmt, o.get('txt_encoding', 'utf-8')) or {}
                notes += [n for n in info.get('notes', []) if n not in notes]
                if fmt != 'txt' and (not os.path.isfile(tmp) or os.path.getsize(tmp) == 0):
                    raise EngineError('결과 파일이 만들어지지 않았습니다')
                pages = info.get('pages')
                if fmt == 'pdf':
                    pdf_pages = pdfops.page_count(tmp)
                    if o.get('verify_pages') and pages and pdf_pages is not None and pdf_pages != pages:
                        warn = True
                        notes.append('쪽수 다름: %s %d쪽 / PDF %d쪽'
                                     % ({'word': 'Word', 'lo': 'LibreOffice'}.get(ekind, '한글'), pages, pdf_pages))
                    pages = pdf_pages or pages
                    if o.get('wm') or o.get('protect'):
                        wm = None
                        if o.get('wm'):
                            wm = dict(o['wm'], text=fill_tokens(o['wm']['text'], src, o, o.get('when')))
                        try:
                            pdfops.postprocess(tmp, tmp2, wm, o.get('protect'))
                            os.replace(tmp2, tmp)
                            if o.get('wm'):
                                notes.append('워터마크')
                            if o.get('protect'):
                                notes.append('인쇄·복사 제한')
                        except Exception as e:
                            _silent_remove(tmp2)
                            warn = True
                            notes.append('PDF 옵션 미적용: %s' % e)
                _place(tmp, dst)
                break
            except Exception as e:
                _silent_remove(tmp)
                _silent_remove(tmp2)
                killed = item.get('_killed')
                if ekind in ('word', 'lo'):
                    # MS Word·LibreOffice가 실패하면(설치가 깨졌거나 정품 인증 창 등) 이번 실행 동안은
                    # 쓰지 않고, 같은 문서를 다음 프로그램(LibreOffice → 한글)으로 바로 다시 변환한다
                    failed_name = {'word': 'MS Word', 'lo': 'LibreOffice'}[ekind]
                    reason = str(e) if isinstance(e, EngineError) else str(e)
                    print('[%s 실패 → 다음 프로그램] %s | %s' % (failed_name, src, reason), file=sys.stderr, flush=True)
                    self.last_fallback_reason = '%s: %s' % (failed_name, reason[:200])
                    nxt = self._fallback_engine(ekind, order)
                    if nxt:
                        eng, ekind = nxt
                        self._cur_engine = eng
                        item.pop('_killed', None)
                        item['started'] = time.time()
                        notes = [n for n in notes if n not in ('MS Word로 변환', 'LibreOffice로 변환')]
                        notes.append('%s 실패 → %s 다시 변환' % (failed_name, {'lo': 'LibreOffice로', 'hwp': '한글로'}[ekind]))
                        attempt = 0
                        continue
                if killed:
                    self._stop_engine(ekind)
                    self._fail(item, '%d초 넘게 응답이 없어 건너뜀 (%s을 다시 시작함)'
                               % (killed, {'word': 'Word', 'lo': 'LibreOffice'}.get(ekind, '한글')),
                               secs=round(time.time() - t0, 1))
                    # 같은 문서의 다른 형식도 멈출 가능성이 높으므로 함께 건너뛴다
                    with self._lock:
                        for other in self._items:
                            if (other['status'] == 'queued' and other['src'] == src
                                    and other.get('batch') == item.get('batch')):
                                self._fail(other, '같은 문서가 앞 형식에서 응답이 없어 건너뜀')
                    return
                if attempt == 1 and ekind == 'hwp' and not eng.alive():
                    try:  # 한글이 비정상 종료됐으면 다시 띄워 한 번 더 시도
                        self._stop_engine(ekind)
                        eng = self._cur_engine = self._get_engine(ekind)
                        continue
                    except Exception as e2:
                        e = e2
                msg = str(e) if isinstance(e, EngineError) else '변환 오류: %s' % e
                self._fail(item, msg, secs=round(time.time() - t0, 1))
                return
        parts = ['완료']
        if pages:
            parts.append('%d쪽' % pages)
        parts += notes
        parts += {'overwrite': ['덮어씀'], 'rename': ['새 이름으로 저장']}.get(how, [])
        self._touch(item, status='done', msg=' · '.join(parts), secs=round(time.time() - t0, 1),
                    pages=pages, warn=warn)
        self._log(item, '완료(확인 필요)' if warn else '완료')

    def _fail(self, item, msg, secs=None):
        self._touch(item, status='error', msg=msg, secs=secs)
        self._log(item, '실패')

    # ---- 폴더별 PDF 합본
    def _after_item(self, item):
        b = self._batches.get(item.get('batch'))
        if not b or not b['opts'].get('merge') or item.get('kind') != 'file':
            return
        with self._lock:
            if any(self._by_id[i]['status'] in ACTIVE for i in b['items'] if i in self._by_id):
                return
            if b['merged_rev'] == b['rev']:
                return
            b['merged_rev'] = b['rev']
            groups = {}
            for iid in b['items']:
                it = self._by_id.get(iid)
                if not it or it['fmt'] != 'pdf' or not it.get('dst'):
                    continue
                if it['status'] == 'done' or (it['status'] == 'skipped' and os.path.isfile(it['dst'])):
                    groups.setdefault(it['folder'], []).append((it['src'], it['dst']))
        for folder, parts in groups.items():
            if len(parts) >= 2:
                self._merge_folder(b, folder, parts)

    def _merge_folder(self, b, folder, parts):
        o = b['opts']
        keywords = [k.strip() for k in re.split(r'[,\n]', o.get('merge_order') or '') if k.strip()]
        parts = sorted(parts, key=lambda p: merge_sort_key(p[0], keywords))
        out_dir = os.path.dirname(parts[0][1])
        pseudo = os.path.join(folder, os.path.basename(folder) + '.pdf')
        stem = render_name(o.get('merge_name') or '{폴더}_합본', pseudo, o, o.get('when'))
        planned = os.path.join(out_dir, stem + '.pdf')
        with self._lock:
            mid = b['merge_items'].get(folder)
            item = self._by_id.get(mid) if mid else None
            if item is None:
                self._seq += 1
                item = {'id': self._seq, 'kind': 'merge', 'batch': b['id'], 'src': folder,
                        'name': '합본 PDF (%d개 문서)' % len(parts), 'folder': folder, 'fmt': 'merge',
                        'status': 'queued', 'msg': '', 'dst': '', 'secs': None, 'pages': None,
                        'warn': False, 'source': o['source'], 'rev': 0}
                self._items.append(item)
                self._by_id[item['id']] = item
                b['merge_items'][folder] = item['id']
        previous = b['merge_out'].get(folder)
        if previous:
            dst, how = previous, 'overwrite'
        else:
            dst, how = resolve_conflict(planned, o['conflict'])
        if dst is None:
            self._touch(item, status='skipped', msg='같은 이름의 합본이 있어 건너뜀', dst=planned,
                        name='합본 PDF (%d개 문서)' % len(parts))
            self._log(item, '건너뜀')
            return
        self._touch(item, status='running', msg='합치는 중', dst=dst, name='합본 PDF (%d개 문서)' % len(parts))
        t0 = time.time()
        tmp = os.path.join(out_dir, TEMP_PREFIX + 'merge_%d.pdf' % item['id'])
        try:
            expected = sum((pdfops.page_count(p) or 0) for _, p in parts)
            entries = [(p, os.path.splitext(os.path.basename(s))[0]) for s, p in parts]
            total = pdfops.merge(entries, tmp, o.get('merge_bookmarks', True), o.get('protect'))
            os.replace(tmp, dst)
        except Exception as e:
            _silent_remove(tmp)
            self._fail(item, '합본을 만들지 못했습니다: %s' % e, secs=round(time.time() - t0, 1))
            return
        b['merge_out'][folder] = dst
        warn = bool(expected and total != expected)
        msg = ['완료', '%d개 문서' % len(parts), '%d쪽' % total]
        if warn:
            msg.append('쪽수 확인 필요 (합계 %d쪽)' % expected)
        if how == 'overwrite':
            msg.append('덮어씀')
        elif how == 'rename':
            msg.append('새 이름으로 저장')
        self._touch(item, status='done', msg=' · '.join(msg), pages=total, warn=warn,
                    secs=round(time.time() - t0, 1))
        self._log(item, '완료')

    # ---- 기록
    def _log(self, item, result):
        try:
            os.makedirs(self._log_dir, exist_ok=True)
            now = datetime.datetime.now()
            path = os.path.join(self._log_dir, '변환기록_%s.csv' % now.strftime('%Y-%m'))
            new = not os.path.exists(path)
            label = '합본' if item.get('kind') == 'merge' else FORMATS[item['fmt']]['label']
            with self._log_lock:
                with open(path, 'a', newline='', encoding='utf-8-sig' if new else 'utf-8') as f:
                    w = csv.writer(f)
                    if new:
                        w.writerow(['일시', '결과', '형식', '원본', '결과 파일', '쪽수', '메시지', '소요(초)', '경로'])
                    w.writerow([now.strftime('%Y-%m-%d %H:%M:%S'), result, label, item['src'],
                                item.get('dst') or '', item.get('pages') or '', item.get('msg') or '',
                                item.get('secs') if item.get('secs') is not None else '',
                                '감시 폴더' if item.get('source') == 'watch' else '직접'])
        except Exception:
            pass


def _place(tmp, dst):
    """작업 폴더의 결과를 목적지로 옮긴다. 임시 이름으로 복사한 뒤 바꿔 반쯤 만든 파일이 남지 않게 한다."""
    part = os.path.join(os.path.dirname(dst), TEMP_PREFIX + os.path.basename(tmp))
    try:
        shutil.copyfile(tmp, part)
        os.replace(part, dst)
    except PermissionError:
        _silent_remove(part)
        raise EngineError('같은 이름의 결과 파일이 다른 프로그램에서 열려 있어 저장하지 못했습니다')
    except OSError as e:
        _silent_remove(part)
        raise EngineError('결과를 저장 폴더로 옮기지 못했습니다: %s' % e)
    _silent_remove(tmp)


def _silent_remove(p):
    try:
        if p and os.path.exists(p):
            os.remove(p)
    except OSError:
        pass
