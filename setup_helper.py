# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 설치·제거 도우미 — 설치.bat이 실행한다.

설치
  1) 켜져 있는 앱 확인
  2) 필요한 파이썬 패키지(pywebview, pywin32, pypdf, reportlab, cryptography) 설치
  3) 한글 자동화 등록 여부 확인
  4) 앱 파일을 %LOCALAPPDATA%\\Programs\\HWP-DOC Converter 에 설치 (관리자 권한 불필요)
     예전 폴더의 설정·감시 폴더·변환 기록을 옮겨 온다.
  5) 바로가기(바탕화면·시작 메뉴·보내기 메뉴) + 윈도우 '설치된 앱'에 등록
설치한 뒤에는 GitHub에 새 버전이 올라오면 앱이 스스로 업데이트한다.

제거:  python setup_helper.py --uninstall   (윈도우 설정 > 앱 > 설치된 앱 > HWP&DOC 변환기 > 제거)
"""
import os
import sys
import time
import shutil
import subprocess
import importlib.util

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
import updater as up  # noqa: E402

NAME = 'HWP&DOC 변환기'
OLD_NAMES = ['HWP 변환기']                     # 예전 바로가기 이름 (정리용)
AUTOSTART_NAME = 'HWP&DOC 변환기 자동실행.lnk'
INSTALL_DIR = os.environ.get('HWPCONV_INSTALL_DIR') or os.path.join(
    os.environ.get('LOCALAPPDATA') or os.path.expanduser('~'), 'Programs', 'HWP-DOC Converter')
DATA_FILES = ('settings.json', 'watch_state.json')
NO_WINDOW = 0x08000000 if sys.platform == 'win32' else 0


def step(n, total, text):
    print('\n[%d/%d] %s' % (n, total, text), flush=True)


def need(module):
    return importlib.util.find_spec(module) is None


def ask(question, default=True):
    if '--yes' in sys.argv:
        return default
    hint = ' [Y/n] ' if default else ' [y/N] '
    try:
        a = input(question + hint).strip().lower()
    except EOFError:
        return default
    return default if not a else a.startswith('y') or a in ('ㅛ', '예', '네')


def same_path(a, b):
    return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))


def app_version(folder):
    return up.current_version(folder) or '?'


def powershell(script, env=None):
    script = '[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\n' + script   # 한글 경로·메시지 깨짐 방지
    return subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', script],
                          env=dict(os.environ, **(env or {})), capture_output=True, text=True,
                          encoding='utf-8', errors='replace', creationflags=NO_WINDOW)


def wait_app_closed():
    if not up.instance_running():
        return True
    print('  ! HWP&DOC 변환기가 켜져 있습니다. 창을 닫은 뒤 Enter를 누르세요.')
    for _ in range(3):
        try:
            input('    (창을 닫았으면 Enter) ')
        except EOFError:
            pass
        time.sleep(1)
        if not up.instance_running():
            return True
    print('  ! 앱이 아직 켜져 있습니다. 그대로 계속하면 설정이 덮어써질 수 있어 멈춥니다.')
    return False


def old_install_dirs():
    """예전 바로가기(바탕화면·보내기 메뉴)가 가리키던 앱 폴더들."""
    if sys.platform != 'win32':
        return []
    ps = r'''
$ws = New-Object -ComObject WScript.Shell
foreach ($place in @('Desktop', 'SendTo')) {
  $dir = [Environment]::GetFolderPath($place)
  if (-not $dir) { continue }
  foreach ($n in ($env:HC_NAMES -split ';')) {
    $f = Join-Path $dir ($n + '.lnk')
    if (Test-Path -LiteralPath $f) { Write-Output $ws.CreateShortcut($f).WorkingDirectory }
  }
}
'''
    try:
        out = powershell(ps, {'HC_NAMES': ';'.join([NAME] + OLD_NAMES)}).stdout
    except Exception:
        return []
    dirs = []
    for line in out.splitlines():
        d = line.strip()
        if d and os.path.isdir(d) and not any(same_path(d, x) for x in dirs):
            dirs.append(d)
    return dirs


def copy_missing_tree(src, dst):
    n = 0
    for root, _dirs, files in os.walk(src):
        rel = os.path.relpath(root, src)
        out_dir = os.path.normpath(os.path.join(dst, rel))
        os.makedirs(out_dir, exist_ok=True)
        for f in files:
            o = os.path.join(out_dir, f)
            if not os.path.exists(o):
                shutil.copy2(os.path.join(root, f), o)
                n += 1
    return n


def migrate_data(target):
    """설정·감시 기록·변환 기록을 옮겨 온다 (설치 폴더에 이미 설정이 있으면 그대로 둔다)."""
    if os.path.exists(os.path.join(target, 'settings.json')):
        print('  설정: 설치 폴더의 기존 설정을 그대로 씁니다.')
        return
    appdata = os.path.join(os.environ.get('APPDATA') or os.path.expanduser('~'), 'HWP변환기')
    candidates = [BASE] + old_install_dirs() + [appdata]
    for c in candidates:
        if same_path(c, target) or not os.path.exists(os.path.join(c, 'settings.json')):
            continue
        for f in DATA_FILES:
            if os.path.exists(os.path.join(c, f)):
                shutil.copy2(os.path.join(c, f), os.path.join(target, f))
        logs = 0
        if os.path.isdir(os.path.join(c, 'logs')):
            logs = copy_missing_tree(os.path.join(c, 'logs'), os.path.join(target, 'logs'))
        print('  옮겨 온 것: 설정·감시 폴더%s (%s)' % (' · 변환 기록' if logs else '', c))
        return
    print('  설정: 처음 설치 (기본 설정으로 시작)')


def install_files(target):
    """앱 파일을 target에 복사하고 설치 정보(.install.json)를 남긴다."""
    files = up.list_app_files(BASE)
    missing = [r for r in up.REQUIRED if r not in files]
    if missing:
        raise RuntimeError('설치 파일이 빠져 있습니다: ' + ', '.join(missing))
    os.makedirs(target, exist_ok=True)
    old = up._read_json(os.path.join(target, '.install.json'), {}) or {}
    if not same_path(BASE, target):
        for rel in files:
            dst = os.path.join(target, *rel.split('/'))
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            tmp = dst + '.~inst'
            shutil.copyfile(os.path.join(BASE, *rel.split('/')), tmp)
            os.replace(tmp, dst)
        for rel in set(old.get('files') or []) - set(files):   # 옛 버전에만 있던 파일 정리
            p = os.path.join(target, *rel.split('/'))
            if up.is_app_file(rel) and os.path.isfile(p):
                os.remove(p)
        shutil.rmtree(os.path.join(target, '__pycache__'), ignore_errors=True)
    now = time.strftime('%Y-%m-%d %H:%M:%S')
    up._write_json(os.path.join(target, '.install.json'), {
        'version': app_version(target), 'files': files, 'installed_at': old.get('installed_at') or now,
        'updated_at': now, 'python': sys.executable})
    with open(os.path.join(target, 'python_path.txt'), 'w', encoding='mbcs' if sys.platform == 'win32' else 'utf-8') as f:
        f.write(sys.executable)                         # 실행_콘솔.bat이 같은 파이썬을 쓰도록
    # 설치한 폴더에서 받아 두었던 옛 업데이트는 버린다
    up.clear_staged(os.path.join(target, 'update'))
    return len(files)


def make_shortcuts(target, pythonw):
    entry = os.path.join(target, 'HWP변환기.pyw')
    icon = os.path.join(target, 'icon.ico')
    env = {'HC_TARGET': pythonw, 'HC_ARGS': '"%s"' % entry, 'HC_DIR': target, 'HC_ICON': icon, 'HC_NAME': NAME,
           'HC_OLD': ';'.join(OLD_NAMES), 'HC_AUTO': AUTOSTART_NAME}
    ps = r'''
$ws = New-Object -ComObject WScript.Shell
function MakeLink($path, $args2, $style) {
  $s = $ws.CreateShortcut($path)
  $s.TargetPath = $env:HC_TARGET
  $s.Arguments = $args2
  $s.WorkingDirectory = $env:HC_DIR
  $s.IconLocation = $env:HC_ICON + ',0'
  $s.Description = 'HWP·DOC 문서를 PDF·HWP·HWPX·DOCX·TXT로 변환'
  if ($style) { $s.WindowStyle = $style }
  $s.Save()
}
foreach ($place in @('Desktop', 'Programs', 'SendTo')) {
  $dir = [Environment]::GetFolderPath($place)
  if (-not $dir) { continue }
  foreach ($old in ($env:HC_OLD -split ';')) {
    if ($old) { Remove-Item -LiteralPath (Join-Path $dir ($old + '.lnk')) -ErrorAction SilentlyContinue }
  }
  MakeLink (Join-Path $dir ($env:HC_NAME + '.lnk')) $env:HC_ARGS 0
  Write-Output ('  OK ' + @{Desktop='바탕화면'; Programs='시작 메뉴'; SendTo='보내기 메뉴'}[$place])
}
$startup = [Environment]::GetFolderPath('Startup')
$auto = Join-Path $startup $env:HC_AUTO
if (Test-Path -LiteralPath $auto) {
  MakeLink $auto ($env:HC_ARGS + ' --minimized') 7
  Write-Output '  OK 윈도우 시작 시 자동 실행 (새 위치로 바꿈)'
}
'''
    out = powershell(ps, env)
    print(out.stdout.rstrip() or '  (출력 없음)')
    if out.returncode != 0:
        print('  ! 바로가기를 만들지 못했습니다:', out.stderr.strip()[:300])


def register_uninstall(target, python):
    import winreg
    size_kb = 0
    for root, _d, files in os.walk(target):
        for f in files:
            try:
                size_kb += os.path.getsize(os.path.join(root, f)) // 1024
            except OSError:
                pass
    values = {
        'DisplayName': NAME, 'DisplayVersion': app_version(target), 'Publisher': 'todayplus',
        'DisplayIcon': os.path.join(target, 'icon.ico'), 'InstallLocation': target,
        'UninstallString': '"%s" "%s" --uninstall' % (python, os.path.join(target, 'setup_helper.py')),
        'URLInfoAbout': up.PAGE_URL, 'InstallDate': time.strftime('%Y%m%d'),
    }
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, up.UNINSTALL_KEY) as k:
        for name, v in values.items():
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, v)
        winreg.SetValueEx(k, 'NoModify', 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(k, 'NoRepair', 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(k, 'EstimatedSize', 0, winreg.REG_DWORD, max(size_kb, 1))


def install():
    version = app_version(BASE)
    print('=' * 60)
    print('  HWP&DOC 변환기 v%s 설치' % version)
    print('  파이썬:', sys.executable, '(%d.%d)' % sys.version_info[:2])
    print('  설치 위치:', INSTALL_DIR)
    print('=' * 60)
    if sys.version_info < (3, 8):
        print('파이썬 3.8 이상이 필요합니다.')
        return 1
    total = 6

    step(1, total, '켜져 있는 앱 확인')
    if not wait_app_closed():
        return 1
    print('  OK')

    step(2, total, '필요한 패키지 확인')
    pkgs = []
    if need('webview'):
        pkgs.append('pywebview')
    if need('win32com'):
        pkgs.append('pywin32')
    for mod, pkg in (('pypdf', 'pypdf'), ('reportlab', 'reportlab'), ('cryptography', 'cryptography')):
        if need(mod):  # PDF 합본·워터마크·인쇄 제한·쪽수 확인용
            pkgs.append(pkg)
    if pkgs:
        print('  설치:', ', '.join(pkgs))
        rc = subprocess.call([sys.executable, '-m', 'pip', 'install', '--upgrade'] + pkgs)
        if rc != 0:
            print('  ! 패키지 설치에 실패했습니다. 인터넷 연결을 확인하고 다시 실행하세요.')
            print('    (pywebview만 실패했다면 브라우저 모드로는 쓸 수 있습니다)')
    else:
        print('  이미 설치되어 있습니다.')

    step(3, total, '한글(한컴오피스) 자동화 확인')
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, 'HWPFrame.HwpObject').Close()
        print('  한글 자동화를 찾았습니다.')
    except Exception:
        print('  ! 한글 자동화를 찾지 못했습니다. 한컴오피스 한글이 설치되어 있는지 확인하세요.')
        print('    설치되어 있다면 한글을 한 번 실행한 뒤 다시 시도해 보세요.')

    step(4, total, '앱 파일 설치')
    try:
        os.makedirs(INSTALL_DIR, exist_ok=True)
        migrate_data(INSTALL_DIR)
        n = install_files(INSTALL_DIR)
        print('  %d개 파일 → %s' % (n, INSTALL_DIR))
    except Exception as e:
        print('  ! 설치하지 못했습니다:', e)
        return 1

    exe_dir = os.path.dirname(sys.executable)
    pythonw = os.path.join(exe_dir, 'pythonw.exe')
    if not os.path.exists(pythonw):
        pythonw = sys.executable
    python = os.path.join(exe_dir, 'python.exe')
    if not os.path.exists(python):
        python = sys.executable

    step(5, total, '바로가기·윈도우 설치된 앱 등록')
    try:
        make_shortcuts(INSTALL_DIR, pythonw)
    except Exception as e:
        print('  ! 바로가기를 만들지 못했습니다:', e)
    try:
        register_uninstall(INSTALL_DIR, python)
        print('  OK 설정 > 앱 > 설치된 앱 (여기서 제거할 수 있습니다)')
    except Exception as e:
        print('  ! 설치된 앱 목록에 등록하지 못했습니다:', e)

    step(6, total, '완료')
    print('  - 바탕화면이나 시작 메뉴의 "HWP&DOC 변환기"로 실행하세요.')
    print('  - 앞으로 GitHub에 새 버전이 올라오면 앱이 알아서 받아 두었다가, 다음에 켤 때 적용합니다.')
    print('  - 탐색기에서 파일/폴더 선택 > 우클릭 > 보내기 > HWP&DOC 변환기 로도 넣을 수 있습니다.')
    if not same_path(BASE, INSTALL_DIR):
        print('  - 지금 이 폴더(%s)는 더 쓰지 않으니 지워도 됩니다.' % BASE)
    if sys.platform == 'win32' and ask('\n  지금 실행할까요?'):
        subprocess.Popen([pythonw, os.path.join(INSTALL_DIR, 'HWP변환기.pyw')], cwd=INSTALL_DIR,
                         creationflags=0x00000008 | 0x00000200, close_fds=True)
    return 0


# ---------------------------------------------------------------- 제거

def remove_shortcuts():
    ps = r'''
foreach ($place in @('Desktop', 'Programs', 'SendTo', 'Startup')) {
  $dir = [Environment]::GetFolderPath($place)
  if (-not $dir) { continue }
  foreach ($n in ($env:HC_NAMES -split ';')) {
    $f = Join-Path $dir $n
    if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -ErrorAction SilentlyContinue; Write-Output ('  삭제 ' + $f) }
  }
}
'''
    names = [NAME + '.lnk', AUTOSTART_NAME] + [n + '.lnk' for n in OLD_NAMES] + ['HWP 변환기 자동실행.lnk']
    out = powershell(ps, {'HC_NAMES': ';'.join(names)})
    print(out.stdout.rstrip() or '  (지울 바로가기 없음)')


def uninstall():
    target = BASE
    print('=' * 60)
    print('  HWP&DOC 변환기 제거')
    print('  위치:', target)
    print('=' * 60)
    if not ask('  HWP&DOC 변환기를 제거할까요?'):
        print('  취소했습니다.')
        return 0
    if not wait_app_closed():
        return 1
    keep = ask('  설정·감시 폴더·변환 기록(logs)은 남겨 둘까요? (나중에 다시 설치하면 이어서 씁니다)')
    if sys.platform == 'win32':
        remove_shortcuts()
        try:
            import winreg
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, up.UNINSTALL_KEY)
            print('  설치된 앱 목록에서 뺐습니다.')
        except OSError:
            pass
    os.chdir(os.path.dirname(target))                   # 폴더를 지울 수 있게 밖으로 나감
    if keep:
        manifest = up._read_json(os.path.join(target, '.install.json'), {}) or {}
        files = set(manifest.get('files') or []) | set(up.list_app_files(target))
        for rel in files:
            p = os.path.join(target, *rel.split('/'))
            if up.is_app_file(rel) and os.path.isfile(p):
                try:
                    os.remove(p)
                except OSError:
                    pass
        for d in ('ui', '__pycache__', 'update'):
            shutil.rmtree(os.path.join(target, d), ignore_errors=True)
        for f in ('.install.json', 'python_path.txt'):
            try:
                os.remove(os.path.join(target, f))
            except OSError:
                pass
        print('  앱 파일을 지웠습니다. 설정·기록은 남겨 두었습니다:', target)
    else:
        shutil.rmtree(target, ignore_errors=True)
        if os.path.exists(target) and sys.platform == 'win32':  # 남은 것은 잠시 뒤 지운다
            subprocess.Popen('cmd /c ping -n 3 127.0.0.1 >nul & rmdir /s /q "%s"' % target,
                             creationflags=0x00000008 | NO_WINDOW, close_fds=True)
        print('  모두 지웠습니다.')
    print('  제거를 마쳤습니다.')
    if '--yes' not in sys.argv:
        try:
            input('  Enter를 누르면 창이 닫힙니다.')
        except EOFError:
            pass
    return 0


if __name__ == '__main__':
    sys.exit(uninstall() if '--uninstall' in sys.argv else install())
