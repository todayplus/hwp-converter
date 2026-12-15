# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 - 감시 폴더.

등록한 폴더를 주기적으로 살펴 새로 들어오거나 수정된 HWP를 자동으로 변환 목록에 올린다.
네트워크 드라이브에서도 동작하도록 파일 시스템 알림 대신 주기 확인 방식을 쓴다.
"""
import os
import json
import time
import threading
import traceback

import converter as cv

SETTLE_SEC = 5  # 저장이 끝났다고 볼 때까지 기다리는 시간


class FolderWatcher:
    def __init__(self, get_settings, jobs, state_path):
        self._get_settings = get_settings
        self._jobs = jobs
        self._path = state_path
        self._lock = threading.Lock()
        self._wake = threading.Event()
        self._pending = {}
        self._state = {}
        try:
            with open(state_path, encoding='utf-8') as f:
                self._state = {k: float(v) for k, v in json.load(f).items()}
        except Exception:
            self._state = {}
        self.status = {'last_scan': 0, 'error': '', 'queued_total': 0}
        threading.Thread(target=self._loop, name='folder-watch', daemon=True).start()

    # ---- 바깥에서 부르는 기능
    def poke(self):
        self._wake.set()

    def baseline(self, folder, recursive, include_hwpx=False, include_word=False):
        """지금 있는 문서는 이미 처리한 것으로 표시한다 (새 문서만 변환)."""
        res = cv.scan_paths([folder], recursive=recursive, include_hwpx=include_hwpx,
                            include_word=include_word, limit=50000)
        with self._lock:
            for f in res['files']:
                try:
                    self._state[os.path.normcase(f['path'])] = os.stat(f['path']).st_mtime
                except OSError:
                    pass
        self._save()
        return res['total']

    def forget(self, folder):
        prefix = os.path.normcase(os.path.abspath(folder)) + os.sep
        with self._lock:
            for k in [k for k in self._state if k.startswith(prefix)]:
                del self._state[k]
        self._save()

    # ---- 내부
    def _save(self):
        with self._lock:
            data = dict(self._state)
        tmp = self._path + '.tmp'
        try:
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False)
            os.replace(tmp, self._path)
        except OSError:
            pass

    def _loop(self):
        time.sleep(2)
        while True:
            s = self._get_settings()
            interval = max(3, int(s.get('watch_interval') or 10))
            if s.get('watch_enabled', True):
                errors = []
                for w in s.get('watch_folders') or []:
                    if not w.get('enabled', True):
                        continue
                    try:
                        self._scan(w, s)
                    except Exception as e:
                        errors.append('%s: %s' % (w.get('path'), e))
                        traceback.print_exc()
                self.status['error'] = errors[0] if errors else ''
                self.status['last_scan'] = time.time()
            self._wake.wait(interval)
            self._wake.clear()

    def _scan(self, w, s):
        folder = w.get('path') or ''
        if not os.path.isdir(folder):
            raise OSError('폴더를 찾을 수 없습니다')
        formats = [f for f in (w.get('formats') or ['pdf']) if f in cv.FORMATS] or ['pdf']
        include_hwpx = bool(s.get('include_hwpx_for_pdf'))
        include_word = bool(s.get('include_word'))
        exclude = cv.clean_folder_name(s.get('subfolder')) if s.get('save_mode') == 'sub' else None
        res = cv.scan_paths([folder], recursive=bool(w.get('recursive')), include_hwpx=include_hwpx,
                            include_word=include_word,
                            exclude_dir=exclude, limit=20000)
        now = time.time()
        new, changed = [], []
        with self._lock:
            for f in res['files']:
                p = f['path']
                key = os.path.normcase(p)
                try:
                    st = os.stat(p)
                except OSError:
                    continue
                done = self._state.get(key)
                if done is not None and st.st_mtime <= done:
                    continue
                sig = (st.st_size, st.st_mtime)
                # 저장 중인 파일은 두 번 연속 같은 크기·시각으로 보일 때까지 기다린다
                if now - st.st_mtime < SETTLE_SEC or self._pending.get(key) != sig:
                    self._pending[key] = sig
                    continue
                self._pending.pop(key, None)
                (changed if done is not None else new).append(p)
                self._state[key] = st.st_mtime
        if new:
            self._jobs.add(new, formats, {'source': 'watch', 'merge': False})
        if changed:  # 원본이 고쳐진 문서는 결과를 새로 만든다
            self._jobs.add(changed, formats, {'source': 'watch', 'merge': False, 'conflict': 'overwrite'})
        if new or changed:
            self.status['queued_total'] += len(new) + len(changed)
            self._save()
