"""연결자본변동표 당기 블록 채우기 — 보고용 재무제표(BS·PL)로 계산.

시스템에는 연결 자본변동표가 없으므로 다음과 같이 만든다 (금액 단위 원).
  · 당기초 행      : 틀 그대로 (이월했다면 작년 당기말 = 새 당기초)
  · 당기순이익 행  : 손익계산서 지배기업지분순이익(이익잉여금 열) · 비지배지분순이익(비지배지분 열)
  · 기타포괄손익 행: 재무상태표 해당 줄의 기초 대비 증감 (기타포괄손익누계액 열)
                    기초 = 틀 DSD 재무상태표 전기 칸 값
  · 그 밖의 변동 행: '-' 로 비우고, 마지막 변동 행에 '당기말 − 당기초 − 위 행들' 차액을 모은다
  · 당기말 행      : 재무상태표 자본 구성 (자본금·자본잉여금·자본조정·기타포괄손익누계액·이익잉여금·비지배지분)
  · 총계 열        : 행마다 다른 열의 합
결과 형식은 dsd_builder.plan 과 같다.
"""
from __future__ import annotations

import re

from dsd_engine import DSDDocument, fmt_amount, norm, parse_amount
from dsd_fs import find_statement_tables, fs_key

_MARK = re.compile(r'\((전기초|전기말|당기초|당기말)\)')

# (열 머리글에 들어 있는 말, 재무상태표 줄 이름)
_COLS = [('자본금', 'Ⅰ.자본금'), ('자본잉여금', 'Ⅱ.자본잉여금'), ('자본조정', 'Ⅲ.자본조정'),
         ('기타포괄손익누계액', 'Ⅳ.기타포괄손익누계액'), ('이익잉여금', 'Ⅴ.이익잉여금'),
         ('비지배지분', '비지배지분')]

# 자본변동표 행 이름에 든 말 → 재무상태표 기타포괄손익 세부 줄
_OCI = [('매도가능', ['매도가능금융자산평가']),
        ('지분법자본변동', ['지분법자본변동', '부의지분법자본변동']),
        ('해외사업환산', ['해외사업환산손익']),
        ('재평가', ['재평가차익']),
        ('파생상품', ['파생상품평가손익'])]


def _won(v) -> int:
    """원 단위 사사오입 — 행·열 합계가 표시값 그대로 맞도록 모든 칸을 정수로 다룬다."""
    v = float(v or 0)
    return int(abs(v) + 0.5) * (1 if v >= 0 else -1)


def find_sce(doc: DSDDocument):
    for t in doc.tables:
        marks = {}
        for i, r in enumerate(t.rows):
            first = next((c for c in r if c.col == 0), None)
            m = _MARK.search(first.text) if first is not None else None
            if m:
                marks[m.group(1)] = i
        if {'당기초', '당기말'} <= set(marks) and marks['당기초'] < marks['당기말']:
            return t, marks['당기초'], marks['당기말']
    return None, None, None


def _sys_value(rows, name):
    k = norm(name)
    for x in rows:
        if norm(x['name']) == k:
            return x.get('cur') or 0
    k = fs_key(name)
    for x in rows:
        if fs_key(x['name']) == k:
            return x.get('cur') or 0
    return None


def _bs_prior(doc, name):
    """틀 DSD 재무상태표 전기 칸 값 (기타포괄손익 세부 줄의 기초)."""
    t = find_statement_tables(doc).get('BS')
    if t is None:
        return None
    pcols = [c for c, h in t.col_headers().items() if '(전)' in h]
    if not pcols:
        return None
    k = fs_key(name)
    for r in t.body_rows():
        first = next((c for c in r if c.col == 0), None)
        if first is not None and fs_key(first.text) == k:
            for pc in pcols:
                cell = t.cell_at(r, pc)
                if cell is not None and cell.text.strip():
                    return parse_amount(cell.text) or 0
            return 0
    return None


def plan_sce_blank(doc: DSDDocument) -> list[dict]:
    """연결자본변동표 당기 블록(당기초 ~ 당기말 행)의 금액 칸을 모두 빈칸으로.
    DART 보고서에서는 당기 자본변동표를 직접 작성하므로 숫자를 넣지 않는다 (전기 블록은 이월값 그대로)."""
    t, c0, c1 = find_sce(doc)
    if t is None:
        return []
    heads = t.col_headers()
    base = {'table_id': 'SCE', 'table_name': '연결자본변동표', 'raw': None, 'review': False,
            'sheet': '', 'dsd_table': t.index, 'new': '', 'message': '', 'expr': '당기 — 빈칸'}
    out = []
    for i in range(c0, c1 + 1):
        row = t.rows[i]
        lab = next((x.text for x in row if x.col == 0), '')
        for cell in row:
            if cell.col == 0:
                continue
            blank = not cell.text.strip()
            out.append(dict(base, row=lab, col=heads.get(cell.col, ''), old=cell.text,
                            status='ok' if blank else 'changed', _cell=cell))
    return out


def plan_blank_cols(doc: DSDDocument, conf: list) -> list[dict]:
    """주석 표의 지정한 열(예: 당기말)을 빈칸으로 — 회사가 DART 편집기에서 직접 쓰는 칸.
    conf: dsd_mapping.json 의 blank = [{id, name, anchor(표 앞 문단 일부), col(열 머리글) 또는 cols: [...],
          caption(선택, 예: '(당기)' — 그 글자가 표 머리에 있는 표만)}].
          cols 에 '*' 를 쓰면 첫 열(행 이름)을 뺀 모든 열. optional=true 면 틀에 그 표가 없을 때 넘어간다.
          drop=true 면 DSD 생성 때 그 열이 모두 비어 있으면 열을 지운다 (drop_empty_cols)."""
    out = []
    for b in conf or []:
        key = norm(b.get('anchor', '')).replace(' ', '')
        want = list(b.get('cols') or [b.get('col', '')])
        cap = norm(b.get('caption', '')).replace(' ', '')
        name = ', '.join(want)
        base = {'table_id': b.get('id', ''), 'table_name': b.get('name', ''), 'raw': None,
                'review': False, 'sheet': '', 'new': '',
                'message': '열이 모두 비면 DSD 생성 때 열을 지웁니다' if b.get('drop') else '',
                'expr': name + (' — 빈칸 · 빈 열 삭제' if b.get('drop') else ' — 빈칸')}
        t = next((x for x in doc.tables if key and key in norm(x.anchor).replace(' ', '')
                  and len(x.rows) > 1 and (not cap or cap in norm(x.caption).replace(' ', ''))
                  and ('*' in want or any(w in x.col_headers().values() for w in want))), None)
        if t is None:
            if not b.get('optional'):                # optional: 해마다 있거나 없는 표 (예: 특수관계자 21.7)
                out.append(dict(base, row='', col=name, old='', status='error',
                                message='DSD 에서 표를 찾지 못함'))
            continue
        heads = t.col_headers()
        cols = [c for c, h in heads.items() if (c != 0 and '*' in want) or h in want]
        for r in t.body_rows():
            lab = next((x.text for x in r if x.col == 0), '')
            for cell in r:
                if cell.col in cols:
                    # _text: 글자 칸(회사명·'해당' 등)도 비운다 — 숫자 비교만 하면 둘 다 '숫자 없음'이라 건너뛴다
                    out.append(dict(base, row=lab, col=heads.get(cell.col, ''), old=cell.text, dsd_table=t.index,
                                    status='ok' if not cell.text.strip() else 'changed', _cell=cell, _text=True))
    return out


def _drop_target(doc: DSDDocument, conf: list):
    """blank 규칙 중 drop=true 인 열에서, 본문 칸이 모두 비어 있고 병합 칸이 걸치지 않은 (규칙, 표, 열) 하나."""
    for b in conf or []:
        if not b.get('drop'):
            continue
        key = norm(b.get('anchor', '')).replace(' ', '')
        want = list(b.get('cols') or [b.get('col', '')])
        cap = norm(b.get('caption', '')).replace(' ', '')
        for t in doc.tables:
            if not (key and key in norm(t.anchor).replace(' ', '') and len(t.rows) > 1
                    and (not cap or cap in norm(t.caption).replace(' ', ''))):
                continue
            for c, h in t.col_headers().items():
                if c == 0 or h not in want:
                    continue
                cover = [x for r in t.rows for x in r if x.col <= c < x.col + x.colspan]
                if any(x.colspan > 1 for x in cover):
                    continue                                  # 병합 머리글이 걸친 열은 그대로 둔다
                if all(not x.text.strip() for x in cover if not x.header):
                    return b, t, c, h
    return None


def drop_empty_cols(doc: DSDDocument, conf: list):
    """blank 규칙 drop=true 열 중 값이 하나도 없는 열을 표에서 지운다 (예: 23.1.1 당기 '사업결합으로 인한 증가').
    칸(TH/TD)과 COLGROUP 의 COL 을 지우고, 표·COLGROUP 너비를 그 COL 너비만큼 줄인다.
    반환: (편집을 반영해 다시 읽은 문서, [{table_id, table_name, dsd_table, col}])"""
    out = []
    for _guard in range(50):
        hit = _drop_target(doc, conf)
        if hit is None:
            break
        b, t, c, h = hit
        txt = doc.text
        for r in t.rows:
            for x in r:
                if x.col == c:
                    a = txt.rfind('<', 0, x.inner_start)
                    e = txt.find(f'</{x.tag}>', x.inner_end)
                    doc.delete_span(a, e + len(x.tag) + 3)
        cg = re.search(r'<COLGROUP\b[^>]*>(.*?)</COLGROUP>', txt[t.start:t.end], re.S)
        if cg:
            cols = list(re.finditer(r'<COL\b[^>]*>(?:\s*</COL>)?', cg.group(1)))
            if len(cols) == t.ncols:
                m = cols[c]
                w = re.search(r'WIDTH="(\d+)"', m.group(0))
                base = t.start + cg.start(1)
                doc.delete_span(base + m.start(), base + m.end())
                if w:
                    for tag in (r'<TABLE\b[^>]*?\bWIDTH="(\d+)"', r'<COLGROUP\b[^>]*?\bWIDTH="(\d+)"'):
                        mw = re.compile(tag).search(txt, t.start, t.end)
                        if mw:
                            doc.replace_span(mw.start(1), mw.end(1), str(max(int(mw.group(1)) - int(w.group(1)), 1)))
        out.append({'table_id': b.get('id', ''), 'table_name': b.get('name', ''), 'dsd_table': t.index, 'col': h})
        doc = DSDDocument.derived(doc)
    return doc, out


def plan_carry_opening(doc: DSDDocument, conf: list) -> list[dict]:
    """(당기)·(전기) 두 표로 된 변동 주석 — 당기 표의 기초 열 = 전기 표의 기말 열(같은 행 이름), 나머지 칸은 빈칸.
    이월 뒤에는 전기 표가 작년 당기 표이므로 기초 = 작년 기말. 전기 표에 없는 행의 기초는 '-'.
    conf: dsd_mapping.json 의 carry_opening = [{id, name, anchor, open(기초 열), close(기말 열)}]."""
    out = []
    for b in conf or []:
        key = norm(b.get('anchor', '')).replace(' ', '')
        oc, cc = b.get('open', '당기초'), b.get('close', '당기말')
        base = {'table_id': b.get('id', ''), 'table_name': b.get('name', ''), 'raw': None, 'review': False,
                'sheet': '', 'message': ''}
        cand = [x for x in doc.tables if key and key in norm(x.anchor).replace(' ', '')
                and len(x.rows) > 1 and x.find_col(oc) is not None and x.find_col(cc) is not None]
        cur = next((x for x in cand if '(당기)' in norm(x.caption).replace(' ', '')), None)
        pri = next((x for x in cand if '(전기)' in norm(x.caption).replace(' ', '')), None)
        if cur is None or pri is None:
            out.append(dict(base, row='', col=oc, old='', new='', status='error', expr='',
                            message='DSD 에서 (당기)·(전기) 표를 찾지 못함'))
            continue

        def lab_of(r):
            return next((x.text for x in r if x.col == 0), '')

        def k(s):
            return re.sub(r'\s+', '', s)

        pci = pri.find_col(cc)
        closing = {}
        for r in pri.body_rows():
            c = pri.cell_at(r, pci)
            if c is not None:
                closing.setdefault(k(lab_of(r)), c.text.strip())
        oci = cur.find_col(oc)
        for r in cur.body_rows():
            lab = lab_of(r)
            for cell in r:
                if cell.col == 0:
                    continue
                if cell.col == oci:
                    new = closing.get(k(lab), '-')
                    expr = f'(전기) 표 {cc}' if k(lab) in closing else '(전기) 표에 없는 행 → -'
                else:
                    new, expr = '', '빈칸'
                out.append(dict(base, row=lab, col=cur.col_headers().get(cell.col, ''), old=cell.text, new=new,
                                expr=expr, dsd_table=cur.index, _cell=cell, _text=True,
                                status='ok' if cell.text.strip() == new else 'changed'))
    return out


def plan_pct_format(doc: DSDDocument, conf: list) -> list[dict]:
    """주석 표의 % 열을 소수점 자리수에 맞춰 다시 쓴다 (예: 3% → 3.00%). 값은 틀 그대로, 표기만.
    conf: dsd_mapping.json 의 pct_format = [{id, name, anchor, col, decimals}]."""
    out = []
    for b in conf or []:
        key = norm(b.get('anchor', '')).replace(' ', '')
        dec = int(b.get('decimals', 2))
        base = {'table_id': b.get('id', ''), 'table_name': b.get('name', ''), 'raw': None, 'review': False,
                'sheet': '', 'message': '', 'expr': f"{b.get('col', '')} — 소수점 {dec}자리"}
        t = next((x for x in doc.tables if key and key in norm(x.anchor).replace(' ', '')
                  and len(x.rows) > 1 and x.find_col(b.get('col', '')) is not None), None)
        if t is None:
            out.append(dict(base, row='', col=b.get('col', ''), old='', new='', status='error',
                            message='DSD 에서 표를 찾지 못함'))
            continue
        ci = t.find_col(b['col'])
        for r in t.body_rows():
            cell = t.cell_at(r, ci)
            m = re.fullmatch(r'\s*(-?\d+(?:\.\d+)?)\s*%\s*', cell.text if cell is not None else '')
            if not m:
                continue
            new = f'{float(m.group(1)):.{dec}f}%'
            lab = next((x.text for x in r if x.col == 0), '')
            out.append(dict(base, row=lab, col=b['col'], old=cell.text, new=new, dsd_table=t.index,
                            status='ok' if cell.text.strip() == new else 'changed', _cell=cell, _text=True))
    return out


def plan_sce(doc: DSDDocument, fs_rows: dict) -> list[dict]:
    t, c0, c1 = find_sce(doc)
    bs, pl = (fs_rows or {}).get('BS') or [], (fs_rows or {}).get('PL') or []
    if t is None or not bs:
        return []
    heads = t.col_headers()
    colmap, total_col = {}, None
    for c, h in heads.items():
        if c == 0:
            continue
        if '총계' in h or h.endswith('합계'):
            total_col = c
            continue
        for key, bs_name in _COLS:
            if key in h and key not in colmap.values():
                colmap[c] = key
                break
    bs_of = dict(_COLS)
    base = {'table_id': 'SCE', 'table_name': '연결자본변동표', 'raw': None, 'review': False,
            'sheet': '보고용 재무제표 (BS·PL 로 계산)', 'dsd_table': t.index}
    out = []

    def err(row, msg):
        out.append(dict(base, row=row, col='', old='', new='', status='error', message=msg, expr=''))

    closing, opening = {}, {}
    for c, key in colmap.items():
        v = _sys_value(bs, bs_of[key])
        if v is None:
            err('', f'재무상태표에서 {bs_of[key]} 줄을 찾지 못함')
            return out
        closing[c] = _won(v)
        oc = t.cell_at(t.rows[c0], c)
        opening[c] = _won(parse_amount(oc.text) if oc is not None else 0)

    moves = list(range(c0 + 1, c1))
    label = lambda i: next((x.text for x in t.rows[i] if x.col == 0), '')
    values = {i: {c: 0 for c in colmap} for i in moves}
    how = {i: '' for i in moves}
    residual_row = None
    for i in moves:
        lab = norm(label(i))
        if '당기순이익' in lab or '당기순손익' in lab:
            for c, key in colmap.items():
                if key == '이익잉여금':
                    values[i][c] = _won(_sys_value(pl, '지배기업지분순이익'))
                elif key == '비지배지분':
                    values[i][c] = _won(_sys_value(pl, '비지배지분순이익'))
            how[i] = '손익계산서 지배기업지분순이익 · 비지배지분순이익'
            continue
        oci = next((names for kw, names in _OCI if kw in lab), None)
        if oci:
            oci_col = next((c for c, k in colmap.items() if k == '기타포괄손익누계액'), None)
            cur = sum(_won(_sys_value(bs, n)) for n in oci)
            pri = sum(_won(_bs_prior(doc, n)) for n in oci)
            if oci_col is not None:
                values[i][oci_col] = cur - pri
            how[i] = f"재무상태표 {' + '.join(oci)} 증감"
            continue
        residual_row = i              # 마지막 '그 밖의 변동' 행에 차액을 모은다
    if residual_row is None:
        err('', '차액을 넣을 변동 행이 없음 (당기순이익·기타포괄손익 외 행이 하나는 있어야 함)')
        return out
    for i in moves:
        if i != residual_row and not how[i]:
            how[i] = '시스템에 없는 항목 — 나머지 변동 행에 합쳐짐'
    for c in colmap:
        assigned = sum(values[i][c] for i in moves if i != residual_row)
        values[residual_row][c] = closing[c] - opening[c] - assigned
    how[residual_row] = '당기말 − 당기초 − 위 행들 (나머지 변동)'
    values[c1] = dict(closing)
    how[c1] = '재무상태표 자본 구성'

    for i in moves + [c1]:
        row = t.rows[i]
        cells = [(c, values[i][c]) for c in colmap]
        if total_col is not None:
            cells.append((total_col, sum(values[i].values())))
        for c, v in cells:
            cell = t.cell_at(row, c)
            if cell is None:
                continue
            new = fmt_amount(v, 0)
            o, n = parse_amount(cell.text), parse_amount(new)
            out.append(dict(base, row=label(i), col=heads.get(c, ''), old=cell.text, new=new, raw=v,
                            status='ok' if (o is not None and o == n) else 'changed',
                            message='', expr=how[i], _cell=cell))
    # 당기말 총계가 재무상태표 자본총계와 다르면 알림
    tot = _sys_value(bs, '자본총계')
    if tot is not None and abs(sum(closing.values()) - tot) > 1:
        err(label(c1), f'자본 구성 합계 {fmt_amount(sum(closing.values()))} 와 재무상태표 자본총계 '
                       f'{fmt_amount(tot)} 가 다름')
    return out
