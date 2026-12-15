# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 설치 도우미 - 설치.bat이 실행한다.

1) 필요한 파이썬 패키지(pywebview, pywin32, pypdf, reportlab, cryptography) 설치
2) 한글 자동화 등록 여부 확인
3) 바탕화면 바로가기 + 탐색기 '보내기' 메뉴 만들기
"""
import os
import sys
import subprocess
import importlib.util

BASE = os.path.dirname(os.path.abspath(__file__))
NAME = 'HWP&DOC 변환기'
OLD_NAMES = ['HWP 변환기']  # 예전 바로가기 이름 (정리용)


def step(n, text):
    print('\n[%d/4] %s' % (n, text), flush=True)


def need(module):
    return importlib.util.find_spec(module) is None


def main():
    print('=' * 56)
    print('  HWP&DOC 변환기 v1.2.1 설치')
    print('  파이썬:', sys.executable, '(%d.%d)' % sys.version_info[:2])
    print('=' * 56)
    if sys.version_info < (3, 8):
        print('파이썬 3.8 이상이 필요합니다.')
        return 1

    step(1, '필요한 패키지 확인')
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

    step(2, '한글(한컴오피스) 자동화 확인')
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, 'HWPFrame.HwpObject').Close()
        print('  한글 자동화를 찾았습니다.')
    except Exception:
        print('  ! 한글 자동화를 찾지 못했습니다. 한컴오피스 한글이 설치되어 있는지 확인하세요.')
        print('    설치되어 있다면 한글을 한 번 실행한 뒤 다시 시도해 보세요.')

    step(3, '바로가기 만들기 (바탕화면 + 탐색기 보내기 메뉴)')
    exe_dir = os.path.dirname(sys.executable)
    pythonw = os.path.join(exe_dir, 'pythonw.exe')
    if not os.path.exists(pythonw):
        pythonw = sys.executable
    entry = os.path.join(BASE, 'HWP변환기.pyw')
    icon = os.path.join(BASE, 'icon.ico')
    env = dict(os.environ, HC_TARGET=pythonw, HC_ARGS='"%s"' % entry, HC_DIR=BASE, HC_ICON=icon, HC_NAME=NAME,
               HC_OLD=';'.join(OLD_NAMES))
    ps = r'''
$ws = New-Object -ComObject WScript.Shell
foreach ($place in @('Desktop', 'SendTo')) {
  $dir = [Environment]::GetFolderPath($place)
  if (-not $dir) { continue }
  foreach ($old in ($env:HC_OLD -split ';')) {
    if ($old) { Remove-Item -LiteralPath (Join-Path $dir ($old + '.lnk')) -ErrorAction SilentlyContinue }
  }
  $s = $ws.CreateShortcut((Join-Path $dir ($env:HC_NAME + '.lnk')))
  $s.TargetPath = $env:HC_TARGET
  $s.Arguments = $env:HC_ARGS
  $s.WorkingDirectory = $env:HC_DIR
  $s.IconLocation = $env:HC_ICON + ',0'
  $s.Description = 'HWP·Word 문서를 PDF·HWP·HWPX·DOCX·TXT로 변환'
  $s.Save()
  Write-Output ('  OK ' + $place)
}
'''
    try:
        out = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ps],
                             env=env, capture_output=True, text=True, encoding='utf-8', errors='replace')
        print(out.stdout.rstrip() or '  (출력 없음)')
        if out.returncode != 0:
            print('  ! 바로가기를 만들지 못했습니다:', out.stderr.strip()[:300])
    except Exception as e:
        print('  ! 바로가기를 만들지 못했습니다:', e)

    # 실행.bat이 같은 파이썬을 쓰도록 경로 저장
    try:
        with open(os.path.join(BASE, 'python_path.txt'), 'w', encoding='mbcs') as f:
            f.write(sys.executable)
    except Exception:
        pass

    step(4, '완료')
    print('  - 바탕화면의 "HWP&DOC 변환기"를 더블클릭해 실행하세요.')
    print('  - 작업 표시줄에 고정: 바로가기 우클릭 > (더 많은 옵션 표시) > 작업 표시줄에 고정')
    print('  - 탐색기에서 파일/폴더 선택 > 우클릭 > 보내기 > HWP&DOC 변환기 로도 바로 넣을 수 있습니다.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
