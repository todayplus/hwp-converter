# -*- coding: utf-8 -*-
"""HWP&DOC 변환기 - 한글로 Word(DOCX) 문서를 열기 전 머리말·꼬리말 높이 맞추기.

Word는 머리말이 위쪽 여백보다 길면 본문을 아래로 밀어 머리말을 모두 보여 준다.
한글은 DOCX를 열 때 '위쪽 여백 - 머리말 거리'를 머리말 칸 높이로 고정하므로, 회사 로고·주소가
들어간 큰 머리말(레터헤드)은 잘리거나 본문과 겹친다. 그래서 한글에 넘기기 전에 임시 사본의
위쪽(아래쪽) 여백을 머리말(꼬리말)이 다 들어갈 만큼 늘려, Word에서 보던 배치에 가깝게 만든다.
원본 파일은 건드리지 않는다.
"""
import io
import os
import re
import math
import shutil
import zipfile
import xml.etree.ElementTree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
PKG_R = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS = {'w': W, 'r': R, 'wp': WP}
EMU_PER_TWIP = 635
SINGLE_LINE = 1.2      # 글자 크기에 대한 한 줄 높이 비율(대략)
GAP = 113              # 머리말과 본문 사이 여유 2mm


def _w(name):
    return '{%s}%s' % (W, name)


def _int(v, default=0):
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return default


class _Measure:
    def __init__(self, default_sz, default_spacing):
        self.default_sz = default_sz          # 반 포인트 단위
        self.default_spacing = default_spacing  # (before, after, line, rule)

    # ---- 문단
    def para(self, p, width):
        ppr = p.find('w:pPr', NS)
        before, after, line, rule = self.default_spacing
        sp = ppr.find('w:spacing', NS) if ppr is not None else None
        if sp is not None:
            before = _int(sp.get(_w('before')), before)
            after = _int(sp.get(_w('after')), after)
            line = _int(sp.get(_w('line')), line)
            rule = sp.get(_w('lineRule')) or rule
        sizes = [_int(s.get(_w('val'))) for s in p.iter(_w('sz'))]
        sz = max([s for s in sizes if s] or [self.default_sz])
        fs_tw = sz / 2.0 * 20  # 글자 크기(twip)
        single = fs_tw * SINGLE_LINE
        if rule == 'exact':
            lh = line
        elif rule == 'atLeast':
            lh = max(line, single)
        else:
            lh = single * (line / 240.0 if line else 1.0)
        text = ''.join(t.text or '' for t in p.iter(_w('t')))
        text_w = sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in text) * fs_tw
        n_lines = max(1, math.ceil(text_w / max(width, 400)))
        img_h = 0
        for ext in p.iter('{%s}extent' % WP):
            img_h = max(img_h, _int(ext.get('cy')) / EMU_PER_TWIP)
        if img_h:
            factor = line / 240.0 if rule not in ('exact', 'atLeast') and line else 1.0
            body = max(n_lines * lh, img_h * factor)
        else:
            body = n_lines * lh
        return before + after + body

    # ---- 표
    def table(self, tbl, width):
        grid = [_int(g.get(_w('w'))) for g in tbl.findall('w:tblGrid/w:gridCol', NS)]
        rows = tbl.findall('w:tr', NS)
        heights, starts, cont = [], [], {}
        for ri, tr in enumerate(rows):
            trh = tr.find('w:trPr/w:trHeight', NS)
            col, cell_max = 0, 0
            for tc in tr.findall('w:tc', NS):
                pr = tc.find('w:tcPr', NS)
                span = _int(pr.find('w:gridSpan', NS).get(_w('val')), 1) if pr is not None and pr.find('w:gridSpan', NS) is not None else 1
                cw = _int(pr.find('w:tcW', NS).get(_w('w'))) if pr is not None and pr.find('w:tcW', NS) is not None else sum(grid[col:col + span]) or width
                mt = mb = 0
                if pr is not None:
                    m = pr.find('w:tcMar', NS)
                    if m is not None:
                        mt = _int(m.find('w:top', NS).get(_w('w'))) if m.find('w:top', NS) is not None else 0
                        mb = _int(m.find('w:bottom', NS).get(_w('w'))) if m.find('w:bottom', NS) is not None else 0
                h = self.blocks(tc, cw) + mt + mb
                vm = pr.find('w:vMerge', NS) if pr is not None else None
                if vm is not None:
                    if vm.get(_w('val')) == 'restart':
                        starts.append((ri, col, h))
                    else:
                        cont.setdefault(col, set()).add(ri)
                else:
                    cell_max = max(cell_max, h)
                col += span
            if trh is not None:
                v, rule = _int(trh.get(_w('val'))), trh.get(_w('hRule')) or 'atLeast'
                h = v if rule == 'exact' else max(v, cell_max)
            else:
                h = cell_max
            heights.append(h)
        for ri, col, h in starts:  # 세로로 합친 칸은 걸친 행 높이 합보다 내용이 길면 마지막 행을 늘린다
            last = ri
            while last + 1 in cont.get(col, set()):
                last += 1
            total = sum(heights[ri:last + 1])
            if h > total:
                heights[last] += h - total
        return sum(heights)

    def blocks(self, parent, width):
        h = 0
        for el in parent:
            if el.tag == _w('p'):
                h += self.para(el, width)
            elif el.tag == _w('tbl'):
                h += self.table(el, width)
            elif el.tag == _w('sdt'):
                c = el.find('w:sdtContent', NS)
                if c is not None:
                    h += self.blocks(c, width)
        return h


def _defaults(z):
    sz, spacing = 20, (0, 0, 240, 'auto')  # Word 기본: 10pt, 줄 간격 1배
    try:
        st = ET.fromstring(z.read('word/styles.xml'))
        d = st.find('w:docDefaults', NS)
        if d is not None:
            s = d.find('w:rPrDefault/w:rPr/w:sz', NS)
            if s is not None:
                sz = _int(s.get(_w('val')), sz)
            sp = d.find('w:pPrDefault/w:pPr/w:spacing', NS)
            if sp is not None:
                spacing = (_int(sp.get(_w('before'))), _int(sp.get(_w('after'))),
                           _int(sp.get(_w('line')), 240), sp.get(_w('lineRule')) or 'auto')
    except Exception:
        pass
    return sz, spacing


def plan(docx_path):
    """구역(섹션)마다 머리말·꼬리말 높이를 재고, 늘려야 할 여백을 돌려준다."""
    with zipfile.ZipFile(docx_path) as z:
        names = set(z.namelist())
        if 'word/document.xml' not in names:
            return []
        doc = z.read('word/document.xml').decode('utf-8')
        rels = {}
        try:
            rr = ET.fromstring(z.read('word/_rels/document.xml.rels'))
            for rel in rr.findall('{%s}Relationship' % PKG_R):
                rels[rel.get('Id')] = 'word/' + rel.get('Target').lstrip('/').replace('word/', '', 1)
        except Exception:
            pass
        sz, spacing = _defaults(z)
        meas = _Measure(sz, spacing)
        out = []
        for m in re.finditer(r'<w:sectPr\b[^>]*>.*?</w:sectPr>', doc, re.S):
            block = m.group(0)
            try:
                sect = ET.fromstring(block.replace('<w:sectPr', '<w:sectPr xmlns:w="%s" xmlns:r="%s"' % (W, R), 1))
            except ET.ParseError:
                continue
            pg_w = _int(sect.find('w:pgSz', NS).get(_w('w')), 11906) if sect.find('w:pgSz', NS) is not None else 11906
            mar = sect.find('w:pgMar', NS)
            if mar is None:
                continue
            top, bottom = _int(mar.get(_w('top'))), _int(mar.get(_w('bottom')))
            hdr, ftr = _int(mar.get(_w('header')), 720), _int(mar.get(_w('footer')), 720)
            left, right = _int(mar.get(_w('left'))), _int(mar.get(_w('right')))
            width = pg_w - left - right
            title_pg = sect.find('w:titlePg', NS) is not None and sect.find('w:titlePg', NS).get(_w('val')) not in ('0', 'false')
            heights, targets = {}, {}
            for kind in ('headerReference', 'footerReference'):
                for ref in sect.findall('w:%s' % kind, NS):
                    target = rels.get(ref.get('{%s}id' % R))
                    typ = ref.get(_w('type')) or 'default'
                    if target in names:
                        try:
                            heights[(kind, typ)] = meas.blocks(ET.fromstring(z.read(target)), width)
                            targets[(kind, typ)] = target
                        except Exception:
                            continue
            # 2쪽부터 쓰는 머리말·꼬리말(기본·짝수)은 여백을 늘린다 — Word도 모든 쪽에서 본문을 민다
            body_hdr = max(heights.get(('headerReference', 'default'), 0), heights.get(('headerReference', 'even'), 0))
            body_ftr = max(heights.get(('footerReference', 'default'), 0), heights.get(('footerReference', 'even'), 0))
            if not title_pg:
                body_ftr = max(body_ftr, heights.get(('footerReference', 'first'), 0))
            change = {}
            if top >= 0 and hdr + body_hdr + GAP > top:
                change['top'] = int(hdr + body_hdr + GAP)
            if bottom >= 0 and ftr + body_ftr + GAP > bottom:
                change['bottom'] = int(ftr + body_ftr + GAP)
            # 1쪽 전용 머리말이 넘치면 1쪽 본문 위로 옮긴다 (첫 구역만)
            first_h = heights.get(('headerReference', 'first'), 0)
            float_first = (title_pg and not out and top >= 0 and hdr + first_h > change.get('top', top)
                           and ('headerReference', 'first') in targets)
            out.append({'span': m.span(), 'top': top, 'bottom': bottom, 'hdr': hdr, 'width': width,
                        'header_h': int(max(body_hdr, first_h)), 'first_h': int(first_h), 'change': change,
                        'float_first': bool(float_first), 'first_target': targets.get(('headerReference', 'first'))})
        return out


NS_DECL = re.compile(r'xmlns:([A-Za-z0-9_]+)="([^"]+)"')


def _root_tag(xml, name):
    m = re.search(r'<%s\b[^>]*>' % re.escape(name), xml)
    return m


def _rels(z, path):
    try:
        return z.read(path).decode('utf-8')
    except KeyError:
        return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="%s"></Relationships>' % PKG_R


def _float_first_header(z, doc, sect, sections_rels):
    """1쪽 전용 머리말(레터헤드)을 1쪽 본문 맨 위의 '쪽 기준 위치 고정 표'로 옮긴다.
    Word처럼 머리말 거리 위치에 그려지고 본문은 그 아래부터 흐르며, 2쪽부터의 여백은 그대로다."""
    target = sect['first_target']
    hdr_xml = z.read(target).decode('utf-8')
    root = _root_tag(hdr_xml, 'w:hdr')
    inner = hdr_xml[root.end():hdr_xml.rindex('</w:hdr>')]
    if not inner.strip():
        return None
    # 머리말이 쓰던 그림·링크 관계를 본문 관계로 옮기고 번호를 새로 붙인다
    hdr_rels_path = 'word/_rels/' + os.path.basename(target) + '.rels'
    new_rels = []
    try:
        rr = ET.fromstring(z.read(hdr_rels_path))
        for i, rel in enumerate(rr.findall('{%s}Relationship' % PKG_R)):
            old, new = rel.get('Id'), 'rIdHdrFit%d' % (i + 1)
            inner = re.sub(r'(r:(?:embed|id|link|pict)=")%s(")' % re.escape(old), r'\g<1>%s\2' % new, inner)
            mode = ' TargetMode="%s"' % rel.get('TargetMode') if rel.get('TargetMode') else ''
            new_rels.append('<Relationship Id="%s" Type="%s" Target="%s"%s/>' % (new, rel.get('Type'), rel.get('Target'), mode))
    except KeyError:
        pass
    inner = re.sub(r'(<wp:docPr\b[^>]*\bid=")(\d+)(")', lambda m: '%s%d%s' % (m.group(1), 90000 + int(m.group(2)), m.group(3)), inner)
    if not re.search(r'<w:p\b[^>]*/>\s*$|</w:p>\s*$', inner.strip()):
        inner += '<w:p/>'
    width = sect['width']
    nil = ''.join('<w:%s w:val="nil"/>' % e for e in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    floating = (
        '<w:tbl><w:tblPr>'
        '<w:tblpPr w:leftFromText="0" w:rightFromText="0" w:topFromText="0" w:bottomFromText="0" '
        'w:vertAnchor="page" w:horzAnchor="margin" w:tblpY="%d"/>'
        '<w:tblOverlap w:val="never"/><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders>%s</w:tblBorders>'
        '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>'
        '<w:tblGrid><w:gridCol w:w="%d"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr>'
        '%s</w:tc></w:tr></w:tbl>' % (sect['hdr'], width, nil, width, width, inner))
    # 머리말에서 쓰던 이름공간이 본문 루트에 없으면 보탠다
    droot = _root_tag(doc, 'w:document')
    have = dict(NS_DECL.findall(droot.group(0)))
    add = ''.join(' xmlns:%s="%s"' % (k, v) for k, v in NS_DECL.findall(root.group(0)) if k not in have)
    if add:
        doc = doc[:droot.end() - 1] + add + doc[droot.end() - 1:]
    body = re.search(r'<w:body>', doc)
    doc = doc[:body.end()] + floating + doc[body.end():]
    empty_hdr = hdr_xml[:root.end()] + '<w:p/></w:hdr>'
    return doc, {target: empty_hdr.encode('utf-8')}, new_rels


def prepare_for_hwp(docx_path, work_dir):
    """한글로 열기 전에 머리말·꼬리말이 여백에 들어가도록 고친 임시 사본을 만든다.
    (임시 사본 경로, 바뀐 내용 설명) — 고칠 게 없으면 (None, '')."""
    try:
        sections = plan(docx_path)
    except Exception:
        return None, ''
    if not any(s['change'] or s.get('float_first') for s in sections):
        return None, ''
    with zipfile.ZipFile(docx_path) as z:
        doc = z.read('word/document.xml').decode('utf-8')
        replace, notes, extra_rels = {}, [], []
        # 1) 여백을 늘리는 구역 (뒤에서부터 고쳐 앞쪽 위치가 흔들리지 않게)
        for s in sorted(sections, key=lambda x: -x['span'][0]):
            if not s['change']:
                continue
            a, b = s['span']
            block = doc[a:b]
            for attr, val in s['change'].items():
                block = re.sub(r'(<w:pgMar\b[^>]*\bw:%s=")-?\d+(")' % attr, r'\g<1>%d\2' % val, block, count=1)
            doc = doc[:a] + block + doc[b:]
            notes.append('머리말 높이에 맞춰 여백 조정')
        # 2) 1쪽 전용 레터헤드는 1쪽 본문 위로
        first = sections[0] if sections else None
        if first and first.get('float_first'):
            try:
                res = _float_first_header(z, doc, first, None)
            except Exception:
                res = None
            if res:
                doc, files, extra_rels = res
                replace.update(files)
                notes.append('1쪽 머리말을 본문 위쪽에 고정')
        if not notes:
            return None, ''
        replace['word/document.xml'] = doc.encode('utf-8')
        if extra_rels:
            rels = _rels(z, 'word/_rels/document.xml.rels')
            rels = rels.replace('</Relationships>', ''.join(extra_rels) + '</Relationships>')
            replace['word/_rels/document.xml.rels'] = rels.encode('utf-8')
        os.makedirs(work_dir, exist_ok=True)
        safe = re.sub(r'[^A-Za-z0-9._-]', '_', os.path.basename(docx_path))
        dst = os.path.join(work_dir, 'fit_%d_%s' % (os.getpid(), safe))
        if not dst.lower().endswith('.docx'):
            dst += '.docx'
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in z.infolist():
                zout.writestr(item, replace.get(item.filename, z.read(item.filename)))
    return dst, ' · '.join(dict.fromkeys(notes))
