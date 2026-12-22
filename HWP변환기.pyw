# -*- coding: utf-8 -*-
# 콘솔 창 없이 HWP&DOC 변환기를 실행한다 (바로가기·보내기 메뉴가 이 파일을 실행).
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import start  # noqa: E402  (받아 둔 업데이트 적용 → 앱 실행)

start.run()
