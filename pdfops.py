# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 - PDF 후처리: 쪽수 확인, 워터마크, 인쇄·복사 제한, 합본."""
import io
import os
import math
import secrets

try:
    from pypdf import PdfReader, PdfWriter, Transformation
    from pypdf.constants import UserAccessPermissions as UAP
    HAVE_PYPDF = True
except Exception:  # 설치.bat을 실행하지 않은 경우
    HAVE_PYPDF = False

try:
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    HAVE_REPORTLAB = True
except Exception:
    HAVE_REPORTLAB = False


def status():
    return {'pypdf': HAVE_PYPDF, 'reportlab': HAVE_REPORTLAB}


def _open(path):
    r = PdfReader(path, strict=False)
    if r.is_encrypted:
        r.decrypt('')  # 열기 암호 없이 인쇄·복사만 막은 PDF는 빈 암호로 열린다
    return r


def page_count(path):
    if not HAVE_PYPDF:
        return None
    try:
        return len(_open(path).pages)
    except Exception:
        return None


# ---------------------------------------------------------------- 워터마크

_FONT = None


def _font():
    global _FONT
    if _FONT:
        return _FONT
    windir = os.environ.get('WINDIR', r'C:\Windows')
    cands = [os.environ.get('HWPCONV_WM_FONT') or '']
    cands += [os.path.join(windir, 'Fonts', n) for n in ('malgunbd.ttf', 'malgun.ttf', 'gulim.ttc', 'batang.ttc')]
    cands += ['/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf',
              '/usr/share/fonts/truetype/nanum/NanumGothic.ttf']
    for p in cands:
        if p and os.path.exists(p):
            try:
                if p.lower().endswith('.ttc'):
                    pdfmetrics.registerFont(TTFont('HCWM', p, subfontIndex=0))
                else:
                    pdfmetrics.registerFont(TTFont('HCWM', p))
                _FONT = 'HCWM'
                return _FONT
            except Exception:
                continue
    try:
        pdfmetrics.registerFont(UnicodeCIDFont('HYGothic-Medium'))
        _FONT = 'HYGothic-Medium'
    except Exception:
        _FONT = 'Helvetica'
    return _FONT


def _wm_page(w, h, wm):
    font = _font()
    text = wm.get('text') or ''
    pos = wm.get('position') or 'diagonal'
    alpha = max(0.03, min(0.9, float(wm.get('opacity') or 15) / 100.0))
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(w, h))
    c.setFillColorRGB(0.42, 0.42, 0.42)
    if pos == 'diagonal':
        try:
            c.setFillAlpha(alpha)
        except Exception:
            pass
        diag = math.hypot(w, h)
        tw = pdfmetrics.stringWidth(text, font, 10) or 1
        size = max(18, min(150, 10 * diag * 0.55 / tw))
        c.saveState()
        c.translate(w / 2, h / 2)
        c.rotate(math.degrees(math.atan2(h, w)))
        c.setFont(font, size)
        c.drawCentredString(0, -size * 0.35, text)
        c.restoreState()
    else:
        try:
            c.setFillAlpha(max(alpha, 0.6))  # 모서리·아래 글씨는 읽을 수 있게
        except Exception:
            pass
        size = 10.5
        c.setFont(font, size)
        if pos == 'top-right':
            c.drawRightString(w - 28, h - 26 - size, text)
        else:
            c.drawCentredString(w / 2, 16, text)
    c.showPage()
    c.save()
    buf.seek(0)
    return PdfReader(buf).pages[0]


# ---------------------------------------------------------------- 보호(인쇄·복사 제한)

def _encrypt(writer, protect):
    perms = UAP(0xFFFFFFFC)
    for flag in (UAP.MODIFY, UAP.ADD_OR_MODIFY, UAP.ASSEMBLE_DOC, UAP.FILL_FORM_FIELDS):
        perms &= ~flag
    if not protect.get('allow_print'):
        perms &= ~UAP.PRINT
        perms &= ~UAP.PRINT_TO_REPRESENTATION
    if not protect.get('allow_copy'):
        perms &= ~UAP.EXTRACT
        perms &= ~UAP.EXTRACT_TEXT_AND_GRAPHICS
    owner = protect.get('owner_pw') or secrets.token_urlsafe(18)
    try:
        writer.encrypt(user_password='', owner_password=owner, permissions_flag=perms, algorithm='AES-128')
    except Exception:
        writer.encrypt(user_password='', owner_password=owner, permissions_flag=perms, algorithm='RC4-128')


def postprocess(src, dst, wm=None, protect=None):
    """워터마크·보호를 적용해 dst에 쓴다. 원본 PDF의 책갈피·링크는 유지한다."""
    if not HAVE_PYPDF:
        raise RuntimeError('pypdf가 없어 PDF 옵션을 적용하지 못했습니다 (설치.bat을 다시 실행하세요)')
    use_wm = bool(wm and wm.get('text'))
    if use_wm and not HAVE_REPORTLAB:
        raise RuntimeError('reportlab이 없어 워터마크를 넣지 못했습니다 (설치.bat을 다시 실행하세요)')
    reader = _open(src)
    writer = PdfWriter(clone_from=reader)
    if use_wm:
        cache = {}
        for page in writer.pages:
            if page.rotation:
                page.transfer_rotation_to_content()
            box = page.mediabox
            x0, y0 = float(box.left), float(box.bottom)
            pw, ph = float(box.width), float(box.height)
            key = (round(pw, 1), round(ph, 1))
            if key not in cache:
                cache[key] = _wm_page(pw, ph, wm)
            page.merge_transformed_page(cache[key], Transformation().translate(x0, y0), over=True)
    if protect:
        _encrypt(writer, protect)
    with open(dst, 'wb') as f:
        writer.write(f)


def merge(entries, dst, bookmarks=True, protect=None):
    """entries: [(pdf 경로, 책갈피 제목)] 순서대로 합쳐 dst에 쓰고 전체 쪽수를 돌려준다."""
    if not HAVE_PYPDF:
        raise RuntimeError('pypdf가 없어 합본을 만들지 못했습니다 (설치.bat을 다시 실행하세요)')
    writer = PdfWriter()
    for path, title in entries:
        reader = _open(path)
        start = len(writer.pages)
        for p in reader.pages:
            writer.add_page(p)
        if bookmarks and len(writer.pages) > start:
            writer.add_outline_item(title, start)
    if protect:
        _encrypt(writer, protect)
    with open(dst, 'wb') as f:
        writer.write(f)
    return len(writer.pages)
