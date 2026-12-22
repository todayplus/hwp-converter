# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 시작 파일 — 받아 둔 새 버전이 있으면 화면을 띄우기 전에 먼저 적용하고 앱을 켠다.

HWP변환기.pyw(바로가기·보내기 메뉴)와 실행_콘솔.bat이 이 파일을 거쳐 앱을 실행한다.
"""
import os
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
if BASE not in sys.path:
    sys.path.insert(0, BASE)


def run():
    if '--no-update' not in sys.argv:
        try:
            import updater
            updater.launch_apply(BASE)
        except Exception:
            pass
        sys.modules.pop('updater', None)  # 새로 바뀐 updater.py를 앱이 다시 불러오도록
    import app
    app.main()


if __name__ == '__main__':
    run()
