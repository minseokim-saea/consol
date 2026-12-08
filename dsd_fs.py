"""보고용 재무제표(BS/PL/CF) → DSD 본문 재무제표 당기 칸 채우기.

DSD 재무제표 표: [과목 | 당기(세부) | 당기(합계) | 전기(세부) | 전기(합계)], 금액 단위 원.
시스템 보고용 재무제표(_compute_report_fs 의 rows: name·kind·cur)를 줄 이름으로 맞춘다.
  1. dsd_fs_mapping.json 에 적힌 짝 (DSD 과목 → 시스템 줄 이름 [여러 줄이면 합계], 부호)
     in = 같은 이름 줄이 여럿일 때 그 구분 줄 아래 것, rename = DSD 과목명도 바꿈
  2. 없으면 이름 자동 매칭 — 번호(Ⅰ. 1. (1))·주석 표시·띄어쓰기·'의'·(손실) 무시
값을 넣을 칸은 틀 DSD 에서 그 줄 금액이 있던 칸(세부/합계)을 따른다.
결과 형식은 dsd_builder.plan 과 같아 미리보기·선택·적용을 함께 쓴다.
"""
from __future__ import annotations

import json
import re
from pathlib import Path

from html import escape as _esc

from dsd_engine import DSDDocument, fmt_amount, norm, parse_amount


def html_escape(s):
    return _esc(str(s), quote=False)

FS_MAPPING_FILE = Path(__file__).with_name('dsd_fs_mapping.json')
STATEMENTS = (('BS', '재무상태표'), ('PL', '손익계산서'), ('CF', '현금흐름표'))


def fs_key(s: str) -> str:
    s = norm(s)
    s = re.sub(r'\(주석[^)]*\)', '', s)
    s = re.sub(r'^(?:(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+|[IVXL]+|\d+|[가-하])\.|\(\d+\)|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+)', '', s)
    s = s.lstrip('.')
    s = s.replace('(손실)', '').replace('(수익)', '').replace('의', '')
    return s


def load_fs_mapping(path=None) -> dict:
    p = Path(path or FS_MAPPING_FILE)
    if not p.exists():
        return {}
    with open(p, encoding='utf-8') as f:
        return json.load(f)


def find_statement_tables(doc: DSDDocument) -> dict:
    """{'BS': Table, ...} — 제목 문단에 표 이름이 있고 머리글에 '(당)' 이 있는 표."""
    out = {}
    for t in doc.tables:
        heads = '/'.join(t.col_headers().values())
        if '(당)' not in heads or len(t.rows) < 5:
            continue
        a = norm(t.anchor)
        for code, name in STATEMENTS:
            if name in a and code not in out:
                out[code] = t
    return out


def _cur_cols(t):
    heads = t.col_headers()
    cols = [c for c, h in heads.items() if '(당)' in h]
    return cols[:2] if len(cols) >= 2 else (cols + cols)[:2]


def plan_fs(doc: DSDDocument, report: dict, mapping: dict | None = None) -> list[dict]:
    """report: {'BS': [rows], 'PL': [...], 'CF': [...]} (rows: name, kind, cur)."""
    mapping = mapping if mapping is not None else load_fs_mapping()
    tables = find_statement_tables(doc)
    out = []
    for code, title in STATEMENTS:
        t = tables.get(code)
        rows = report.get(code) or []
        if t is None or not rows:
            continue
        sub_col, tot_col = _cur_cols(t)
        by_name: dict[str, list[int]] = {}
        for i, x in enumerate(rows):
            by_name.setdefault(norm(x['name']), []).append(i)
            by_name.setdefault('~' + fs_key(x['name']), []).append(i)
        rules = {}
        for m in (mapping.get(code) or []):
            rules[(norm(m['dsd']), int(m.get('nth', 1)))] = m
        used, ptr, seen = set(), 0, {}
        matched_row = {}                  # 시스템 줄 번호 → DSD 행 번호 (줄 추가 위치용)
        for ri, r in enumerate(t.rows):
            if ri < t.header_rows:
                continue
            first = next((c for c in r if c.col == 0), None)
            if first is None or not first.text.strip():
                continue
            lab = first.text
            seen[norm(lab)] = seen.get(norm(lab), 0) + 1
            nth = seen[norm(lab)]
            sub, tot = t.cell_at(r, sub_col), t.cell_at(r, tot_col)
            item = {'table_id': code, 'table_name': '연결' + title, 'row': lab, 'col': '당기',
                    'old': '', 'new': '', 'raw': None, 'status': 'error', 'message': '',
                    'review': False, 'sheet': '보고용 재무제표', 'expr': '', 'dsd_table': t.index}
            rule = rules.get((norm(lab), nth))
            if rule is not None and rule.get('skip'):
                continue
            if not any(c.text.strip() for c in (sub, tot) if c is not None):
                continue                  # '자 산' 같은 구분 제목 줄 (틀에 금액 없음)
            if rule is not None:
                names = rule['sys'] if isinstance(rule['sys'], list) else [rule['sys']]
                # in: 같은 이름 줄이 여러 개일 때 이 구분 줄 아래의 것만 (예: 투자활동 현금유입액)
                lo = -1
                if rule.get('in'):
                    hs = by_name.get(norm(rule['in']), [])
                    lo = hs[0] if hs else len(rows)
                idx = []
                for nm in names:
                    pool = [i for i in by_name.get(norm(nm), []) if i > lo]
                    cand = [i for i in pool if i not in used] or pool
                    if not cand:
                        idx = None
                        break
                    idx.append(cand[0])
                item['expr'] = (' + '.join(names) + (' × -1' if rule.get('sign') == -1 else '')
                                + (f" ÷ {float(rule['div']):,.0f}" if rule.get('div') else '')
                                + (f" ({rule['in']} 아래)" if rule.get('in') else ''))
                if idx is None:
                    item['message'] = f'매핑한 시스템 줄을 찾지 못함: {names}'
                    out.append(item)
                    continue
            else:
                cand = [i for i in by_name.get('~' + fs_key(lab), []) if i not in used]
                if not cand:
                    has_num = any(c.text.strip() for c in (sub, tot) if c is not None)
                    if not has_num:
                        continue          # '자 산' 같은 구분 제목 줄
                    item['message'] = '시스템 보고용 재무제표에서 같은 이름의 줄을 찾지 못함 — 매핑 필요'
                    out.append(item)
                    continue
                nxt = [i for i in cand if i >= ptr]
                idx = [nxt[0] if nxt else cand[0]]
                item['expr'] = rows[idx[0]]['name']
            for i in idx:
                used.add(i)
                matched_row[i] = ri
            ptr = max(idx) + 1
            val = sum((rows[i].get('cur') or 0) for i in idx) * (rule.get('sign', 1) if rule else 1)
            if rule is not None and rule.get('div'):
                q = val / float(rule['div'])          # 주당 금액 — 원 단위 사사오입
                val = int(abs(q) + 0.5) * (1 if q >= 0 else -1)
            # 틀에서 금액이 있던 칸, 없으면 시스템 줄 종류로 결정
            if tot is not None and tot.text.strip() and (sub is None or not sub.text.strip()):
                cell = tot
            elif sub is not None and sub.text.strip():
                cell = sub
            else:
                kind = rows[idx[0]].get('kind')
                cell = tot if (kind == 'subtotal' and tot is not None) else (sub or tot)
            if cell is None:
                item['message'] = '쓸 칸이 없음'
                out.append(item)
                continue
            item['col'] = '당기 합계' if cell is tot and tot is not sub else '당기'
            item['old'] = cell.text
            item['raw'] = val
            item['new'] = fmt_amount(val, 0)
            item['_cell'] = cell
            o, n = parse_amount(item['old']), parse_amount(item['new'])
            item['status'] = 'ok' if (o is not None and n is not None and o == n) else 'changed'
            if rule is not None and rule.get('rename') and norm(lab) != norm(rule['rename']):
                item['_rename'] = (first, rule['rename'])
                item['row'] = f"{lab} → {rule['rename']}"
                item['status'] = 'changed'
            out.append(item)
        before = (mapping.get('insert_before') or {}).get(code) or {}
        labels = (mapping.get('insert_label') or {}).get(code) or {}
        out += _plan_inserts(doc, t, code, title, rows, used, matched_row, sub_col, tot_col, before, labels)
    if report.get('SUBS'):
        out += plan_subs(doc, report['SUBS'], mapping.get('subsidiaries') or {})
    out += plan_notes(doc, report, mapping.get('notes') or [])
    if report.get('A2ROLL') and mapping.get('afs_roll'):
        out += plan_afs_roll(doc, report, mapping['afs_roll'])
    if report.get('IPROLL') and mapping.get('ip_roll'):
        out += plan_ip_roll(doc, report, mapping['ip_roll'])
    for key in ('ppe_roll', 'intangible_roll'):          # 8.1 유형자산 / 9.1 무형자산
        conf = mapping.get(key)
        if conf and report.get(conf.get('report', 'PPEROLL')):
            out += plan_ppe_roll(doc, report, conf)
    for key in ('dep_by_account', 'amort_by_account', 'retirement_by_account'):   # 8.4 / 9.2 / 11.3 퇴직급여
        conf = mapping.get(key)
        if conf and (report.get('CF') if conf.get('total_ref') else report.get(conf.get('report', 'DEP84'))):
            out += plan_dep_by_account(doc, report, conf)
    if mapping.get('cogs') and report.get('COGS16'):                        # 16 매출원가
        out += plan_cogs(doc, report, mapping['cogs'])
    if mapping.get('goodwill') and report.get('GOODWILL') is not None:      # 9.3 영업권
        out += plan_goodwill(doc, report, mapping['goodwill'])
    if mapping.get('borrowings') and report.get('BORROW') is not None:      # 10.1 차입금
        import dsd_borrow
        out += dsd_borrow.plan_borrowings(doc, report['BORROW'], mapping['borrowings'], bool(report.get('_carry')))
    if mapping.get('maturity') and report.get('MATURITY') is not None:      # 부채성 금융상품 만기분석
        import dsd_borrow
        out += dsd_borrow.plan_maturity(doc, report, mapping['maturity'])
    return out


def plan_dep_by_account(doc: DSDDocument, report: dict, conf: dict) -> list[dict]:
    """주석 '감가상각비(무형자산상각액)가 포함되어 있는 계정과목별 금액' 표의 당기 열.
      합계     = report[conf['report']]['total'] (현금정산표 최종값 — 8.4: 4300301+5300301, 9.2: 4300302+5300302)
                 conf['total_ref'] 가 있으면 그 재무제표 줄 (11.3: 'CF:퇴직급여')
                 conf['less'] 가 있으면 report[less] 의 total·sga 를 합계·판관비에서 뺀다 (11.3: IFRS 적용회사)
      판관비   = conf['sga_ref'] 재무제표 줄 (기본 'PL:감가상각비') − report[...]['sga_less'] (투자부동산상각비)
      제조원가 = 합계 − 판관비 (표 단위로 반올림한 값끼리 빼서 세로 합을 맞춘다)
    conf: anchor, col(당기 열 머리글), rows {total|sga|mfg: 행 문구('|' 대안)}"""
    total_ref = conf.get('total_ref')
    dep = {} if total_ref else report.get(conf.get('report', 'DEP84')) or {}
    t = doc.find_table(conf['anchor'], int(conf.get('nth', 1)), conf.get('caption', ''))
    base = {'table_id': conf.get('id', ''), 'table_name': conf.get('name', ''),
            'sheet': '현금흐름표 · 손익계산서' if total_ref else '현금정산표 · 손익계산서', 'review': False}
    if t is None:
        return [dict(base, row='', col='', old='', new='', raw=None, status='error',
                     expr='', message='DSD 에서 표를 찾지 못함')]
    less = (report.get(conf['less']) or {'error': '제외할 회사 자료가 없음 — 미리보기를 다시 실행하세요'}) if conf.get('less') else {}
    if dep.get('error') or less.get('error'):
        return [dict(base, row='', col='', old='', new='', raw=None, status='error',
                     expr='', message=dep.get('error') or less['error'])]
    unit = _unit_of(t)

    def rnd(x):
        return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)

    want = _lab_key(conf.get('col', '당기'))
    ci = next((c for c, h in t.col_headers().items() if c != 0 and _lab_key(h) == want), None)
    if ci is None:
        return [dict(base, row='', col=conf.get('col', '당기'), old='', new='', raw=None, status='error',
                     expr='', message='당기 열을 찾지 못함')]
    sga_ref = conf.get('sga_ref', 'PL:감가상각비')
    try:
        sga_raw = _sys_value(report, sga_ref)
        total_raw = _sys_value(report, total_ref) if total_ref else float(dep.get('total') or 0)
    except KeyError as e:
        return [dict(base, row='', col='', old='', new='', raw=None, status='error', expr='',
                     message=str(e.args[0]))]
    sga_less = float(dep.get('sga_less') or 0)           # 8.4: 손익계산서 줄에 섞인 투자부동산상각비
    sga_raw -= sga_less
    codes = ' + '.join(f'현금정산표 {c}' for c in (dep.get('by_code') or {}))
    total_raw -= float(less.get('total') or 0)
    sga_raw -= float(less.get('sga') or 0)
    tail = ' − IFRS 적용회사' if less else ''

    def who(i):                                          # 뺀 회사별 금액
        return 'IFRS 적용회사 제외: ' + ', '.join(f'{n} {fmt_amount(rnd(v[i]))}' for n, v in less['by'].items()) if less else ''

    vals = {'total': (rnd(total_raw), total_raw, (total_ref or codes or '현금정산표 감가상각비') + tail),
            'sga': (rnd(sga_raw), sga_raw, sga_ref + (' − 투자부동산상각비(4300304)' if sga_less else '') + tail)}
    vals['mfg'] = (vals['total'][0] - vals['sga'][0], total_raw - sga_raw, '합계 − 판매비와관리비')
    labs = {}
    for key, lab in (conf.get('rows') or {}).items():
        for x in str(lab).split('|'):
            labs[_lab_key(x)] = key
    out = []
    for r in t.body_rows():
        lab = next((x.text for x in r if x.col == 0), '')
        key = labs.get(_lab_key(lab))
        if key not in vals:
            continue
        v, raw, expr = vals[key]
        it = _ppe_item(dict(base, sheet='손익계산서' if key == 'sga' else base['sheet']),
                       t, r, ci, t.col_headers(), lab, v, raw, expr)
        if less and key != 'mfg' and it['status'] != 'error':
            it['message'] = ' · '.join(x for x in (it.get('message'), who(0 if key == 'total' else 1)) if x)
        out.append(it)
    return out


def plan_cogs(doc: DSDDocument, report: dict, conf: dict) -> list[dict]:
    """주석 16 매출원가 (당기). 당기·전기가 각각 두 칸(세부 | 금액)인 표.
      금액 줄       : 손익계산서 줄 (conf['lines'] {행: 'PL:줄이름'}), 합계 = 그 줄들의 합
      기초·기말제품 : 재무상태표 제품의 전기말·당기말. 시스템에 전기 재무상태표가 없으면 틀 DSD 재무상태표에서
      당기제품제조원가 : report['COGS16'] gross + elim (app._cogs16_mfg)
      타계정대체    : 제품매출원가 − 기초 − 당기제품제조원가 + 기말
    틀이 작년 DSD 면 전기 칸 = 틀의 당기 칸."""
    data, carry = report['COGS16'], bool(report.get('_carry'))
    base = {'table_id': conf.get('id', ''), 'table_name': conf.get('name', ''), 'review': False, 'message': '',
            'sheet': '손익계산서'}

    def err(msg, row=''):
        return dict(base, row=row, col='', old='', new='', raw=None, status='error', expr='', message=msg)

    t = doc.find_table(conf['anchor'], 1, conf.get('caption', ''))
    heads = t.col_headers() if t is not None else {}
    cur, pri = ([c for c in sorted(heads) if c and _lab_key(heads[c]) == h] for h in ('당기', '전기'))
    if t is None or len(cur) != 2 or len(pri) != 2:
        return [err('DSD 에서 매출원가 표를 찾지 못함')]
    if data.get('error'):
        return [err(data['error'])]
    unit = _unit_of(t)

    def rnd(x):
        return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)

    try:
        lines = {k: _sys_value(report, ref) for k, ref in conf['lines'].items()}
        close = _sys_value(report, conf['stock'])
    except KeyError as e:
        return [err(str(e.args[0]))]
    name = conf['stock'].partition(':')[2]
    open_ = next((float(r.get('pri') or 0) for r in report.get('BS') or [] if norm(r.get('name')) == norm(name)), 0.0)
    src = '보고용 재무상태표 제품 (전기말)'
    if not open_:                                        # 전기 자료가 시스템에 없는 기간
        bs = find_statement_tables(doc).get('BS')
        want = '당기' if carry else '전기'
        src = f"틀 DSD 재무상태표 제품 ({'작년 당기말' if carry else '전기말'})"
        if bs is not None:
            cols = _cur_cols(bs)
            row = next((r for r in bs.body_rows() if r and norm(r[0].text) == norm(name)), None)
            cells = [c for c in (row or []) if c.col and (c.col in cols) == (want == '당기')]
            open_ = next((v for v in (parse_amount(c.text) for c in cells) if v), 0.0) * _unit_of(bs)
    if not open_:
        return [err('기초제품재고액(전기말 재무상태표 제품)을 찾지 못해 채우지 않음')]
    main = next(iter(lines))                             # 첫 줄 = 제품매출원가
    mfg = data['gross'] + data['elim']
    v = {k: rnd(x) for k, x in lines.items()}
    a, b, c = rnd(open_), rnd(mfg), rnd(close)
    det = conf['detail']
    note = (f"패키지 당기총제조비용 합 {data['gross']:,.0f}, 제품매출원가 연결조정·내부거래 {data['elim']:,.0f}"
            + ('. 공사·임대원가라 뺀 회사: ' + ', '.join(f'{k} {x:,.0f}' for k, x in data['excluded'].items())
               if data.get('excluded') else ''))
    vals = {det['open']: (cur[0], a, src, '재무상태표', ''),
            det['mfg']: (cur[0], b, '5400000 합 + 4200102 연결조정·내부거래', '패키지 PL_MF · 연결정산표', note),
            det['other']: (cur[0], v[main] - a - b + c, '제품매출원가 − 기초 − 당기제품제조원가 + 기말', '역산', ''),
            det['close']: (cur[0], -c, '-' + conf['stock'], '재무상태표', ''),
            conf['total']: (cur[1], sum(v.values()), '위 매출원가 줄의 합', '손익계산서', '')}
    vals.update({k: (cur[1], v[k], conf['lines'][k], '손익계산서', '') for k in lines})
    vals = {_lab_key(k): x for k, x in vals.items()}
    out, seen = [], set()
    for r in t.body_rows():
        lab = next((x.text.strip() for x in r if x.col == 0), '')
        k = _lab_key(lab)
        if k not in vals:
            if lab:
                out.append(err('매핑에 없는 줄 — 직접 확인', lab))
            continue
        seen.add(k)
        ci, val, expr, sheet, msg = vals[k]
        if carry:
            for x, y in zip(cur, pri):
                old, dst = t.cell_at(r, x), t.cell_at(r, y)
                if old is None or dst is None or not (old.text.strip() or dst.text.strip()):
                    continue
                out.append(dict(base, row=lab, col=heads[y], old=dst.text, new=old.text.strip(), raw=None, sheet='',
                                expr='틀의 당기 = 전기', dsd_table=t.index, _cell=dst, _text=True,
                                status='ok' if dst.text.strip() == old.text.strip() else 'changed'))
        it = _ppe_item(dict(base, sheet=sheet), t, r, ci, heads, lab, val, val * unit, expr)
        it['message'] = it['message'] or msg
        out.append(it)
    out += [err('틀 DSD 에 이 줄이 없음 — 직접 확인', k) for k in vals if k not in seen]
    return out


def plan_goodwill(doc: DSDDocument, report: dict, conf: dict) -> list[dict]:
    """주석 9.3 영업권 — 주석합산 F2 영업권 명세의 '수기조정 후' 금액.
    report['GOODWILL'] = {'rows': [{name, amount(원)}], 'errors': [...]}

      내역 표       : 당기말 = 명세 금액 (전기말은 이월이 채운다)
      변동내역 (당기): 기초 = 틀의 기말(작년 기말)만 채우고 나머지(증가~기말)는 빈칸 — 회사가 직접 쓴다.
                      틀이 작년 DSD(report['_carry'])일 때만. 같은 해 틀이면 이 표는 건드리지 않는다.
    명세에 없는 회사 줄은 '-', 틀에 없는 회사는 합계 위에 줄을 추가한다. 합계 = 명세 합계를 반올림한 값이고,
    단수차이는 금액이 있는 마지막 회사에 넣어 세로 합을 맞춘다.
    conf: names({명세 이름: DSD 이름}), total, tables[{id, name, anchor, caption, close, open, sheet}]"""
    gw = report.get('GOODWILL') or {}
    base0 = {'sheet': '주석합산 F2 영업권 명세 (수기조정 후)', 'review': False, 'raw': None, 'message': ''}
    names = conf.get('names') or {}
    total_key = _lab_key(conf.get('total', '합계'))
    amounts = {}                                         # DSD 이름 → 원
    for r in gw.get('rows') or []:
        nm = names.get(r['name'], r['name'])
        amounts[nm] = amounts.get(nm, 0.0) + float(r.get('amount') or 0)
    out = [dict(base0, table_id='9.3', table_name='영업권', row='', col='', old='', new='', status='error',
                expr='', message=f'영업권 명세 확인 필요: {e}') for e in gw.get('errors') or []]
    if not any(amounts.values()):
        return out or [dict(base0, table_id='9.3', table_name='영업권', row='', col='', old='', new='',
                            status='error', expr='', message='영업권 명세에 금액이 없어 채우지 않음')]
    for tc in conf.get('tables') or []:
        if tc.get('open') and not report.get('_carry'):
            continue
        base = dict(base0, table_id=tc.get('id', ''), table_name=tc.get('name', ''))
        t = doc.find_table(tc['anchor'], 1, tc.get('caption', ''))
        heads = {c: h for c, h in t.col_headers().items() if c != 0} if t is not None else {}
        by_head = {_lab_key(h): c for c, h in heads.items()}
        cci, oci = by_head.get(_lab_key(tc['close'])), by_head.get(_lab_key(tc.get('open')))
        rows, total_row = [], None
        for r in (t.body_rows() if t is not None else []):
            lab = next((c.text.strip() for c in r if c.col == 0), '')
            if _lab_key(lab) == total_key:
                total_row = r
                break
            if lab:
                rows.append((lab, r))
        if cci is None or total_row is None or not rows or (tc.get('open') and oci is None):
            out.append(dict(base, row='', col=tc['close'], old='', new='', status='error', expr='',
                            message='DSD 에서 표(당기말·합계 칸)를 찾지 못함'))
            continue
        unit = _unit_of(t)

        def rnd(x):
            return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)

        vals = {_lab_key(k): rnd(v) for k, v in amounts.items()}
        raws = {_lab_key(k): v for k, v in amounts.items()}
        in_tpl = {_lab_key(lab) for lab, _r in rows}
        new_names = [k for k in amounts if vals[_lab_key(k)] and _lab_key(k) not in in_tpl]
        total = rnd(sum(amounts.values()))
        diff = total - sum(vals.values())
        shown = [_lab_key(lab) for lab, _r in rows] + [_lab_key(k) for k in new_names]
        plug = next((k for k in reversed(shown) if vals.get(k)), None)
        if diff and plug:
            vals[plug] += diff

        def expr_of(k):
            return '영업권 명세' + (f' (단수차이 {fmt_amount(diff, 0)} 포함)' if diff and k == plug else '')

        def put(r, lab, val, raw, expr):
            if oci is None:
                out.append(_ppe_item(base, t, r, cci, heads, lab, val, raw, expr))
                return
            close = t.cell_at(r, cci)
            for ci in heads:
                cell = t.cell_at(r, ci)
                if cell is None:
                    continue
                new = ((close.text.strip() if close is not None else '') or '-') if ci == oci else ''
                out.append(dict(base, row=lab, col=heads[ci], old=cell.text, new=new, sheet='',
                                expr='틀의 기말 = 전기말' if ci == oci else '빈칸 — 직접 입력',
                                dsd_table=t.index, _cell=cell, _text=True,
                                status='ok' if cell.text.strip() == new else 'changed'))

        for lab, r in rows:
            k = _lab_key(lab)
            put(r, lab, vals.get(k, 0), raws.get(k, 0.0), expr_of(k) if k in vals else '영업권 명세에 없음 → -')
        ri = t.rows.index(rows[-1][1])
        a, b = t.row_spans[ri]
        pos = t.row_spans[t.rows.index(total_row)][0]
        sep = doc.text[b:t.row_spans[ri + 1][0]]
        for nm in new_names:
            k = _lab_key(nm)
            shown_col, shown_val = (cci, fmt_amount(vals[k], 0)) if oci is None else (oci, '-')
            content = {0: html_escape(nm), shown_col: shown_val}
            blank = '-' if oci is None else ''
            it = iter([c.col for c in t.rows[ri]])
            new_row = re.sub(r'(<T[DE][^>]*>)(.*?)(</T[DE]>)',
                             lambda m: m.group(1) + content.get(next(it), blank) + m.group(3),
                             doc.raw_span(a, b), flags=re.S)
            new_row = re.sub(r'ACODE="[^"]*"', 'ACODE=""', new_row)
            out.append(dict(base, row=nm, col='줄 추가', old='', new=shown_val,
                            raw=raws[k] if oci is None else None, status='changed',
                            expr=expr_of(k) if oci is None else '기초 -, 나머지 빈칸', dsd_table=t.index,
                            message='틀 DSD 에 없는 회사 — 합계 위에 줄을 추가합니다',
                            _insert=(pos, new_row + sep)))
        put(total_row, '합계', total, sum(amounts.values()), '영업권 명세 합계')
    return out


def plan_ppe_roll(doc: DSDDocument, report: dict, conf: dict) -> list[dict]:
    """주석 '유형자산 변동내역'·'무형자산 변동내역' (당기) 표 — 주석합산 F1·F2 순액 변동표의 '수기조정 후' 금액(원).
    report[conf['report']] = {줄 키: {자산 구분 키|total: 원}}

    conf (dsd_fs_mapping.json ppe_roll · intangible_roll):
      report : 값 묶음 이름 (기본 'PPEROLL'), sheet : 미리보기에 보일 출처
      rows : {줄 키: DSD 행 문구 ('|' 로 대안, 공백·(*) 무시)}
      cols : {DSD 열 머리글: 자산 구분 키}  — 'total' 열은 같은 행 다른 열의 합
      plug : 단수차이·틀에 없는 줄 금액을 넣는 줄 키 (기본 'others' = 기타(*))
    열마다 기초 + 변동 = 기말 이 표 단위로 맞도록 plug 줄 = 기말 − 기초 − 다른 변동 줄."""
    roll = report.get(conf.get('report', 'PPEROLL')) or {}
    t = doc.find_table(conf['anchor'], int(conf.get('nth', 1)), conf.get('caption', ''))
    base = {'table_id': conf.get('id', ''), 'table_name': conf.get('name', ''),
            'sheet': conf.get('sheet', '주석합산 F1 순액 변동표 (수기조정 후)'), 'review': False}
    if t is None:
        return [dict(base, row='', col='', old='', new='', raw=None, status='error',
                     expr='', message='DSD 에서 표를 찾지 못함')]
    unit = _unit_of(t)

    def rnd(x):
        return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)

    def lk(x):
        return _lab_key(x).replace('(*)', '')

    heads = {c: h for c, h in t.col_headers().items() if c != 0}
    col_conf = {lk(k): v for k, v in (conf.get('cols') or {}).items()}
    cols = {ci: col_conf[lk(h)] for ci, h in heads.items() if lk(h) in col_conf}
    lab_to_key = {}
    for key, labs in (conf.get('rows') or {}).items():
        for lab in str(labs).split('|'):
            lab_to_key[lk(lab)] = key
    found = {}                                   # 줄 키 → DSD 행
    for r in t.body_rows():
        key = lab_to_key.get(lk(next((x.text for x in r if x.col == 0), '')))
        if key and key not in found:
            found[key] = r
    plug = conf.get('plug', 'others')
    var_keys = conf.get('var_keys') or []
    cats = [c for c in cols.values() if c != 'total']
    vals = {}                                    # (줄 키, 구분) → 표 단위 값
    exprs = {}
    for c in cats:
        for key in ['beginning', 'ending', 'cost', 'accum'] + var_keys:
            vals[(key, c)] = rnd(float((roll.get(key) or {}).get(c) or 0))
        missing = [k for k in var_keys if k != plug and k not in found and vals[(k, c)]]
        others = vals[('ending', c)] - vals[('beginning', c)] - sum(
            vals[(k, c)] for k in var_keys if k != plug and k in found)
        diff = others - vals[(plug, c)] - sum(vals[(k, c)] for k in missing)
        e = f"{plug} {fmt_amount(vals[(plug, c)], 0)}"
        if missing:
            e += ', 표에 없는 줄: ' + ', '.join(f'{k} {fmt_amount(vals[(k, c)], 0)}' for k in missing)
        exprs[c] = f"기말 − 기초 − 다른 변동 줄 (= {e}, 단수차이 {fmt_amount(diff, 0) if diff else '0'})"
        vals[(plug, c)] = others
    out = []
    for key, r in found.items():
        lab = next((x.text for x in r if x.col == 0), '')
        row_sum = 0
        for ci, c in sorted(cols.items()):
            if c == 'total':
                continue
            v = vals.get((key, c), 0)
            row_sum += v
            raw = float((roll.get(key) or {}).get(c) or 0)
            expr = exprs[c] if key == plug else f'{key}.{c}'
            out.append(_ppe_item(base, t, r, ci, heads, lab, v, raw, expr))
        for ci, c in cols.items():
            if c == 'total':
                out.append(_ppe_item(base, t, r, ci, heads, lab, row_sum, row_sum * unit, '같은 행 다른 열의 합'))
    return out


def _ppe_item(base, t, r, ci, heads, lab, val, raw, expr):
    cell = t.cell_at(r, ci)
    it = dict(base, row=lab, col=heads.get(ci, ''), old=cell.text if cell is not None else '',
              new=fmt_amount(val, 0), raw=raw, expr=expr, message='', status='error')
    if cell is None:
        it['message'] = '칸을 찾지 못함'
        return it
    it['dsd_table'] = t.index
    it['_cell'] = cell
    o, n = parse_amount(it['old']), parse_amount(it['new'])
    it['status'] = 'ok' if (o is not None and n is not None and o == n) else 'changed'
    return it


def plan_ip_roll(doc: DSDDocument, report: dict, conf: dict) -> list[dict]:
    """주석 '투자부동산의 변동내역' (당기) 표 — 주석합산 A3 4. 투자부동산 증감내역의 구분별 '연결조정 반영 후' 줄(원).

    conf (dsd_fs_mapping.json ip_roll):
      caption : 당기 표 머리 글자 ('(당기)')
      rows    : {DSD 행 문구: {cat: 주석합산 구분 키, bs: 기말 = 보고용 재무제표 줄 (목록이면 합)}}
      cols    : {DSD 열 머리글: [항목 키 ...]}   (공백 무시)
      plug    : 차액을 넣는 열 — 머리글이 이 글자로 끝나는 열 (기본 '등', 예: '사업결합에 의한 증가 등')
      total   : 합계 행 문구 (기본 '합계')
    행마다 기말 = 재무상태표 금액, plug 열 = 기말 − (다른 열 합) — 단수차이·환율변동효과·틀에 없는 열 금액이 모인다.
    plug 열이 없으면 표에 없는 항목·환율효과를 메시지로 알리고 확인필요로 표시한다.
    합계 행 = 위 행들 (표 단위로 반올림한 값)의 합."""
    roll = report.get('IPROLL') or {}
    t = doc.find_table(conf['anchor'], int(conf.get('nth', 1)), conf.get('caption', ''))
    base = {'table_id': conf.get('id', ''), 'table_name': conf.get('name', ''),
            'sheet': '주석합산 A3-4 (연결조정 반영 후)', 'review': False}
    if t is None:
        return [dict(base, row='', col='', old='', new='', raw=None, status='error',
                     expr='', message='DSD 에서 표를 찾지 못함')]
    unit = _unit_of(t)

    def rnd(x):
        return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)

    heads = {c: h for c, h in t.col_headers().items() if c != 0}
    col_keys = {_lab_key(k): v for k, v in (conf.get('cols') or {}).items()}
    plug_suffix = conf.get('plug', '등')
    plug_col = next((c for c, h in heads.items() if _lab_key(h).endswith(plug_suffix)), None)
    end_col = next((c for c, h in heads.items() if col_keys.get(_lab_key(h)) == ['ending']), None)
    all_keys = {k for v in col_keys.values() for k in v}
    out = []

    def add(cell, lab, ci, val, raw, expr, review=False, msg=''):
        h = heads.get(ci, '')
        it = dict(base, row=lab, col=h, old=cell.text if cell is not None else '',
                  new=fmt_amount(val, 0), raw=raw, expr=expr, message=msg, review=review, status='error')
        if cell is None:
            it['message'] = '칸을 찾지 못함'
        else:
            it['dsd_table'] = t.index
            it['_cell'] = cell
            o, n = parse_amount(it['old']), parse_amount(it['new'])
            it['status'] = 'ok' if (o is not None and n is not None and o == n) else 'changed'
        out.append(it)

    totals = {}
    total_row = None
    total_key = _lab_key(conf.get('total', '합계'))
    rows_conf = {_lab_key(k): (k, v) for k, v in (conf.get('rows') or {}).items()}
    for r in t.body_rows():
        lab = next((x.text for x in r if x.col == 0), '')
        k = _lab_key(lab)
        if k == total_key:
            total_row = r
            continue
        if k not in rows_conf:
            continue
        _name, rc = rows_conf[k]
        vals = roll.get(rc['cat']) or {}
        try:
            bs = rc.get('bs')
            ending_raw = (sum(_sys_value(report, x) for x in bs) if isinstance(bs, list)
                          else _sys_value(report, bs)) if bs else float(vals.get('ending') or 0)
        except KeyError as e:
            out.append(dict(base, row=lab, col='', old='', new='', raw=None, status='error', expr='',
                            message=str(e.args[0])))
            continue
        ending = rnd(ending_raw)
        placed, used = {}, set()
        for ci, h in heads.items():
            keys = col_keys.get(_lab_key(h))
            if keys is None or ci in (plug_col, end_col):
                continue
            raw = sum(float(vals.get(x) or 0) for x in keys)
            placed[ci] = (rnd(raw), raw, ' + '.join(keys))
            used.update(keys)
        # 표에 열이 없는 항목 (환율변동효과 포함) → plug 열
        plug_keys = [x for x in (col_keys.get(_lab_key(heads[plug_col]), []) if plug_col is not None else [])]
        rest = [x for x in list(all_keys - {'ending', 'beginning'}) + ['fx_effect']
                if x not in used and x not in plug_keys]
        rest_amt = {x: rnd(float(vals.get(x) or 0)) for x in rest if rnd(float(vals.get(x) or 0))}
        if plug_col is not None:
            pk_raw = sum(float(vals.get(x) or 0) for x in plug_keys)
            plug_val = ending - sum(v for v, _r, _e in placed.values())
            diff = plug_val - rnd(pk_raw) - sum(rest_amt.values())
            expr = f"기말(재무상태표) − 다른 열 합 (= {' + '.join(plug_keys) or '-'} {fmt_amount(rnd(pk_raw), 0)}"
            if rest_amt:
                expr += ', 표에 없는 항목: ' + ', '.join(f'{x} {fmt_amount(v, 0)}' for x, v in rest_amt.items())
            expr += f", 단수차이 {fmt_amount(diff, 0) if diff else '0'})"
            placed[plug_col] = (plug_val, plug_val * unit, expr)
        foot = sum(v for v, _r, _e in placed.values())
        for ci, (val, raw, expr) in sorted(placed.items()):
            add(t.cell_at(r, ci), lab, ci, val, raw, expr)
            totals[ci] = totals.get(ci, 0) + val
        if end_col is not None:
            msg, review = '', False
            if plug_col is None and foot != ending:
                review = True
                msg = (f'열 합 {fmt_amount(foot, 0)} ≠ 기말 {fmt_amount(ending, 0)} (차이 {fmt_amount(ending - foot, 0)}'
                       + (', 표에 없는 항목: ' + ', '.join(f'{x} {fmt_amount(v, 0)}' for x, v in rest_amt.items())
                          if rest_amt else '') + ') — 틀에 열을 추가하거나 직접 맞춰주세요')
            add(t.cell_at(r, end_col), lab, end_col, ending, ending_raw,
                ' + '.join(rc['bs']) if isinstance(rc.get('bs'), list) else str(rc.get('bs') or 'ending'),
                review, msg)
            totals[end_col] = totals.get(end_col, 0) + ending
    if total_row is not None:
        tlab = next((x.text for x in total_row if x.col == 0), '합계')
        for ci in heads:
            if ci in totals:
                add(t.cell_at(total_row, ci), tlab, ci, totals[ci], totals[ci] * unit, '위 행들의 합')
    return out


def plan_afs_roll(doc: DSDDocument, report: dict, conf: dict) -> list[dict]:
    """주석 '매도가능증권 변동내역' 당기 열 — 주석합산 A2 2. 유가증권 증감내역의 '연결조정 반영 후' 줄(원).

    conf (dsd_fs_mapping.json afs_roll):
      rows   : {DSD 행 문구: [A2-2 항목 키 ...]}  (값 = 항목 합, 표 단위로 반올림)
      plug   : 차액을 넣는 행 — 문구가 이 글자로 끝나는 행 (기본 '등', 예: '사업결합에 의한 증가 등')
      ending : 기말 행 문구, bs : 기말 = 보고용 재무제표 줄 ('BS:매도가능증권')
    기말은 항상 재무상태표 금액. plug 행 = 기말 − (다른 행 합) 이라 단수차이·환율변동효과가 여기 모인다.
    틀에 없는 행의 금액도 plug 행에 더한다."""
    roll = report.get('A2ROLL') or {}
    t = doc.find_table(conf['anchor'], int(conf.get('nth', 1)), conf.get('caption', ''))
    base = {'table_id': conf.get('id', ''), 'table_name': conf.get('name', ''),
            'sheet': '주석합산 A2-2 (연결조정 반영 후)', 'review': False}
    if t is None:
        return [dict(base, row='', col=conf.get('col', ''), old='', new='', raw=None, status='error',
                     expr='', message='DSD 에서 표를 찾지 못함')]
    ci = t.find_col(conf.get('col', '당기'))
    if ci is None:
        return [dict(base, row='', col=conf.get('col', ''), old='', new='', raw=None, status='error',
                     expr='', message='열 을(를) 찾지 못함')]
    unit = _unit_of(t)

    def rnd(x):
        return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)

    def row_cell(label):
        want = _lab_key(label)
        for r in t.body_rows():
            if any(x.col < ci and _lab_key(x.text) == want for x in r):
                return t.cell_at(r, ci), next((x.text for x in r if x.col == 0), label)
        return None, label

    plug_suffix = conf.get('plug', '등')
    plug_cell, plug_lab = None, ''
    for r in t.body_rows():
        lab = next((x.text for x in r if x.col == 0), '')
        if _lab_key(lab).endswith(plug_suffix):
            plug_cell, plug_lab = t.cell_at(r, ci), lab
            break
    end_cell, end_lab = row_cell(conf.get('ending', '기말금액'))
    try:
        ending_raw = _sys_value(report, conf.get('bs', 'BS:매도가능증권'))
    except KeyError as e:
        return [dict(base, row=conf.get('ending', '기말금액'), col=conf.get('col', ''), old='', new='',
                     raw=None, status='error', expr='', message=str(e.args[0]))]
    ending = rnd(ending_raw)

    out, used, missing = [], 0, []

    def add(cell, lab, val, raw, expr):
        it = dict(base, row=lab, col=conf.get('col', '당기'), old=cell.text if cell is not None else '',
                  new=fmt_amount(val, 0), raw=raw, expr=expr, message='', status='error')
        if cell is None:
            it['message'] = '행 을(를) 찾지 못함'
        else:
            it['dsd_table'] = t.index
            it['_cell'] = cell
            o, n = parse_amount(it['old']), parse_amount(it['new'])
            it['status'] = 'ok' if (o is not None and n is not None and o == n) else 'changed'
        out.append(it)

    plug_keys = []
    for label, keys in (conf.get('rows') or {}).items():
        raw = sum(float(roll.get(k) or 0) for k in keys)
        if _lab_key(label).endswith(plug_suffix):
            plug_keys = keys
            continue
        cell, lab = row_cell(label)
        if cell is None:
            if rnd(raw):
                missing.append(f'{label} {fmt_amount(rnd(raw), 0)}')
            continue
        val = rnd(raw)
        used += val
        add(cell, lab, val, raw, ' + '.join(keys))
    plug_val = ending - used
    plug_raw = sum(float(roll.get(k) or 0) for k in plug_keys)
    expr = f"기말(재무상태표) − 다른 행 합 (= {' + '.join(plug_keys)} {fmt_amount(rnd(plug_raw), 0)}"
    diff = plug_val - rnd(plug_raw)
    if missing:
        expr += f", 틀에 없는 행: {', '.join(missing)}"
    expr += f", 단수차이 {fmt_amount(diff, 0) if diff else '0'})"
    if plug_cell is None:
        out.append(dict(base, row=f'…{plug_suffix}', col=conf.get('col', ''), old='', new='', raw=None,
                        status='error', expr=expr, message=f"'{plug_suffix}'(으)로 끝나는 행을 찾지 못함"))
    else:
        add(plug_cell, plug_lab, plug_val, plug_val * unit, expr)
    add(end_cell, end_lab, ending, ending_raw, conf.get('bs', 'BS:매도가능증권'))
    return out


def _lab_key(s) -> str:
    return re.sub(r'\(\*\d+\)|\s', '', str(s or ''))


def _sys_value(report, ref):
    """'BS:사채#2' → 보고용 재무제표 BS 의 두 번째 '사채' 줄 당기값. 앞에 '-' 면 부호 반대."""
    sign = -1 if ref.startswith('-') else 1
    ref = ref.lstrip('-')
    stmt, _, name = ref.partition(':')
    if stmt in ('CF1', 'CF3'):                           # 'CF3:2100201::유동성대체' → 계열사 패키지 CF3(CF1) 제3자 합 (app._cf3_third)
        cf3 = report.get(stmt) or {}
        if cf3.get('error') or name not in cf3:
            raise KeyError(cf3.get('error') or f'패키지 {stmt} 합계에 {name} 이 없음 — 미리보기를 다시 실행하세요')
        return sign * float(cf3[name] or 0)
    if stmt in ('L5CR', 'L5DR'):                         # 'L5CR:2100301,2100391' → 주석합산 L5 1-1 비현금거래 계정 대변(차변) KRW 합
        l5 = report.get('L5') or {}
        if l5.get('error') or not l5:
            raise KeyError(l5.get('error') or '주석합산 L5 비현금거래 결과가 없음 — 미리보기를 다시 실행하세요')
        side = l5['cr' if stmt == 'L5CR' else 'dr']
        return sign * sum(float(side.get(c.strip()) or 0) for c in name.split(','))
    if stmt == 'F1':                                     # 'F1:cost:1220411:cip_transfer' → 주석합산 F1 섹션·계정 항목 KRW (연결조정 반영 후)
        f1 = report.get('F1') or {}
        if f1.get('error') or not f1:
            raise KeyError(f1.get('error') or '주석합산 F1 유형자산 변동 결과가 없음 — 미리보기를 다시 실행하세요')
        sec, code, key = name.split(':')
        row = (f1.get(sec) or {}).get(code)
        if row is None:
            raise KeyError(f'주석합산 F1 {sec} 표에 계정 {code} 이 없음')
        return sign * float(row.get(f'krw_{key}') or 0)
    if stmt in ('PPEROLL', 'INTROLL'):                   # 'PPEROLL:to_investment_property:total' → 주석합산 F1(F2) 순액 변동표 줄·열 (수기조정 후)
        roll = report.get(stmt) or {}
        key, _, col = name.partition(':')
        if key not in roll:
            raise KeyError(f'주석합산 {"F1 유형자산" if stmt == "PPEROLL" else "F2 무형자산"} 순액 변동표에 {key} 줄이 없음')
        return sign * float((roll[key] or {}).get(col or 'total') or 0)
    if stmt == 'AGG':                                    # 'AGG:a5_rou_changes:krw_acquisition' → 주석합산 항목의 KRW 합계값
        key, _, field = name.partition(':')
        agg = (report.get('AGG') or {}).get(key)
        if agg is None or field not in agg:
            raise KeyError(f'주석합산 {key} 결과에 {field} 이 없음 — 미리보기를 다시 실행하세요')
        return sign * float(agg[field] or 0)
    if stmt == 'TB':                                     # 'TB:2200501' → 연결정산표 계정 최종값
        tb = report.get('TB') or {}
        if name not in tb:
            raise KeyError(f'연결정산표에 계정 {name} 이 없음')
        return sign * float(tb[name] or 0)
    name, _, nth = name.partition('#')
    hits = [r for r in (report.get(stmt) or []) if norm(r.get('name')) == norm(name)]
    k = int(nth or 1)
    if len(hits) < k:
        raise KeyError(f'보고용 재무제표 {stmt} 에 “{name}” 줄이 없음')
    return sign * float(hits[k - 1].get('cur') or 0)


def plan_notes(doc: DSDDocument, report: dict, conf: list) -> list[dict]:
    """주석 표 칸을 보고용 재무제표 줄 값으로 (dsd_fs_mapping.json 의 notes).

    notes[]: {id, name, anchor, caption?, nth?, unit?, cells[]}
      cells[]: row (행 문구 — 그 행 앞쪽 칸 중 하나와 일치, 공백·(*1) 무시), nth (같은 문구 몇 번째),
               col (열 머리글), sys ('BS:줄이름' 또는 목록 = 합계, '#2' = 같은 이름 두 번째, '-' = 차감,
               'TB:계정코드' = 연결정산표 계정 최종값, 'CF3:코드::증감내역' / 'CF1:…' = 계열사 패키지 CF3(CF1) 제3자 합,
               'L5CR:코드,코드' / 'L5DR:…' = 주석합산 L5 비현금거래 계정 대변/차변 KRW 합,
               'F1:섹션:코드:항목' = 주석합산 F1 유형자산 변동 계정별 항목 (연결조정 반영 후),
               'PPEROLL:줄:열' / 'INTROLL:…' = 주석합산 F1/F2 순액 변동표 (수기조정 후, 열 기본 total),
               'AGG:항목키:krw_…' = 주석합산 항목의 KRW 합계값 (app 미리보기에서 넣는 항목만))
               sheet (이 칸만 출처 시트 표시를 바꿀 때)
               또는 const (고정값), sign, div (나눈 뒤 원 단위 반올림), unit (기본: 표 단위), review,
               optional (틀에 그 행이 없으면 오류 없이 넘어감)
    틀 칸의 숫자 뒤 글자(' 원', ' 주')는 그대로 붙인다."""
    out = []
    for tb in conf:
        base = {'table_id': tb.get('id', ''), 'table_name': tb.get('name', ''),
                'sheet': tb.get('sheet', '보고용 재무제표')}
        t = doc.find_table(tb['anchor'], int(tb.get('nth', 1)), tb.get('caption', ''))
        for c in tb.get('cells', []):
            refs = c.get('sys') if isinstance(c.get('sys'), list) else ([c['sys']] if c.get('sys') else [])
            item = dict(base, row=c['row'], col=c['col'], old='', new='', raw=None, status='error',
                        sheet=c.get('sheet', base['sheet']),
                        review=bool(c.get('review')), message='',
                        expr=' + '.join(refs) if refs else str(c.get('const', '')))
            out.append(item)
            if t is None:
                item['message'] = 'DSD 에서 표를 찾지 못함'
                continue
            item['dsd_table'] = t.index
            ci = t.find_col(c['col'])
            if ci is None:
                item['message'] = '열 을(를) 찾지 못함'
                continue
            want, k, cell = _lab_key(c['row']), int(c.get('nth', 1)), None
            for r in t.body_rows():
                if any(x.col < ci and _lab_key(x.text) == want for x in r):
                    k -= 1
                    if k == 0:
                        cell = t.cell_at(r, ci)
                        break
            if cell is None:
                if c.get('optional'):                    # 틀에 이 행이 없으면 넘어감 (해마다 생기거나 없어지는 행)
                    out.remove(item)
                    continue
                item['message'] = '행 을(를) 찾지 못함'
                continue
            unit = c.get('unit', tb.get('unit')) or _unit_of(t)
            try:
                terms = [float(c['const'])] if 'const' in c else [_sys_value(report, x) for x in refs]
            except KeyError as e:
                item['message'] = str(e.args[0])
                continue
            if len(terms) > 1 and not c.get('div'):
                # 표의 합계는 단위로 반올림한 줄들의 합 (표 안에서 합계가 맞도록)
                terms = [int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1) * unit for x in terms]
            val = sum(terms) * c.get('sign', 1)
            if c.get('div'):
                q = val / float(c['div'])
                val, unit = int(abs(q) + 0.5) * (1 if q >= 0 else -1), 1
            item['old'] = cell.text
            item['raw'] = val
            m = re.search(r'\s*[^\d\s,().\-]+\s*$', cell.text)
            item['new'] = fmt_amount(val / unit, 0) + (m.group(0).rstrip() if m else '')
            item['_cell'] = cell
            o, n = parse_amount(item['old']), parse_amount(item['new'])
            item['status'] = 'ok' if (o is not None and n is not None and o == n) else 'changed'
    return out


def _co_key(s: str) -> str:
    """회사명 비교용 — (주)·(*1) 표시, 띄어쓰기·문장부호, 대소문자 무시."""
    s = re.sub(r'\(\*\d+\)|\(주\)|주식회사|\(미제출\)', '', str(s or ''))
    return re.sub(r'[\s.,()·\-]', '', s).lower()


def _unit_of(t) -> int:
    cap = norm(t.caption)
    for k, u in (('백만원', 1000000), ('천원', 1000)):
        if k in cap:
            return u
    return 1


def plan_subs(doc: DSDDocument, subs: dict, conf: dict) -> list[dict]:
    """주석 '주요 종속기업의 요약재무현황' 표 — 회사별 자산·부채·매출·당기순손익을 연결정산표 회사 열 값으로.

    subs : {연결정산표 회사 열 이름: {'1000000': 값, ...}} (원 단위)
    conf : dsd_fs_mapping.json 의 subsidiaries — anchor(표 앞 문단), cols({DSD 열: 계정코드}),
           companies({DSD 회사명: 연결정산표 회사 열 이름})."""
    anchor = conf.get('anchor') or '주요 종속기업의 요약재무현황'
    cols = conf.get('cols') or {}
    by_co = {_co_key(k): v for k, v in subs.items()}
    names = {_co_key(k): v for k, v in (conf.get('companies') or {}).items()}
    tname = '주요 종속기업 요약재무현황'
    akey = norm(anchor).replace(' ', '')
    t = next((x for x in doc.tables
              if akey in norm(x.anchor).replace(' ', '') and len(x.rows) > 1
              and any(h in x.col_headers().values() for h in cols)), None)
    if t is None:
        return [{'table_id': '주석1', 'table_name': tname, 'row': '', 'col': '', 'old': '', 'new': '',
                 'raw': None, 'status': 'error', 'review': False, 'sheet': '연결정산표', 'expr': '',
                 'message': f'DSD 에서 “{anchor}” 표를 찾지 못함'}]
    unit = _unit_of(t)
    heads = t.col_headers()
    out = []
    for r in t.body_rows():
        first = next((c for c in r if c.col == 0), None)
        lab = first.text.strip() if first is not None else ''
        if not lab:
            continue
        co = names.get(_co_key(lab))
        vals = by_co.get(_co_key(co)) if co else None
        for ci, h in heads.items():
            if ci == 0 or h not in cols:
                continue
            cell = t.cell_at(r, ci)
            item = {'table_id': '주석1', 'table_name': tname, 'row': lab, 'col': h,
                    'old': cell.text if cell is not None else '', 'new': '', 'raw': None,
                    'status': 'error', 'review': False, 'sheet': '연결정산표', 'dsd_table': t.index,
                    'expr': f'{co or "?"} · {h}({cols[h]})', 'message': ''}
            out.append(item)
            if cell is None:
                item['message'] = '병합된 칸이라 쓸 수 없음'
                continue
            if co is None:
                item['message'] = 'dsd_fs_mapping.json subsidiaries.companies 에 이 회사가 없음'
                continue
            if vals is None:
                item['message'] = f'연결정산표에 “{co}” 열이 없음'
                continue
            raw = float(vals.get(cols[h]) or 0)
            item['raw'] = raw
            item['new'] = fmt_amount(raw / unit, 0)
            item['_cell'] = cell
            o, n = parse_amount(item['old']), parse_amount(item['new'])
            item['status'] = 'ok' if (o is not None and n is not None and o == n) else 'changed'
    return out


def _dsd_row_index(t, label):
    """틀 DSD 표에서 과목명이 label 과 같은 첫 행 번호 (주석 표시·번호·띄어쓰기 무시)."""
    key = fs_key(label)
    for ri, r in enumerate(t.rows):
        if ri < t.header_rows:
            continue
        lab = next((c.text for c in r if c.col == 0), '')
        if lab.strip() and fs_key(lab) == key:
            return ri
    return None


def _plan_inserts(doc, t, code, title, rows, used, matched_row, sub_col, tot_col, before=None, labels=None):
    """시스템에 금액이 있는데 틀 DSD 에 없는 세부 줄 → 앞 계정 줄 아래에 새 줄로 추가.
    빠지면 소계·합계가 맞지 않으므로 기본 적용. 이미 쓰인 소계의 하위 줄(예: 매출원가 세부)은 제외.
    before = {시스템 줄 이름: DSD 과목명} — 그 과목 바로 위에 추가 (dsd_fs_mapping.json 의 insert_before).
    labels = {시스템 줄 이름: DSD 에 쓸 과목명} — 새 줄 과목명을 바꿔 쓴다 (insert_label)."""
    before = {norm(k): v for k, v in (before or {}).items()}
    labels = {norm(k): v for k, v in (labels or {}).items()}
    skip = set(used)
    for s in used:
        # 소계만 DSD 한 줄로 쓰이고 하위 줄은 하나도 안 쓰였으면 (예: 매출원가) 하위 줄은 추가하지 않는다
        if rows[s].get('kind') == 'subtotal':
            lv = rows[s].get('level', 0)
            kids = []
            for k in range(s + 1, len(rows)):
                if rows[k].get('level', 0) <= lv:
                    break
                kids.append(k)
            if kids and not any(k in used for k in kids):
                skip.update(kids)
    pri_cols = [c for c, h in t.col_headers().items() if '(전)' in h]
    pri_sub = pri_cols[0] if pri_cols else None

    def is_detail(ri):
        r = t.rows[ri]
        s, tt = t.cell_at(r, sub_col), t.cell_at(r, tot_col)
        return s is not None and s.text.strip() and not (tt is not None and tt.text.strip())

    out, pending = [], {}
    for k, x in enumerate(rows):
        if k in skip or x.get('kind') != 'detail' or abs(x.get('cur') or 0) < 0.5:
            continue
        target = _dsd_row_index(t, before[norm(x['name'])]) if norm(x['name']) in before else None
        if target is not None and target - 1 >= t.header_rows:
            anchor = target - 1           # 지정한 과목 바로 위 = 그 앞 행 아래
        else:
            prev = [i for i in matched_row if i < k]
            if not prev:
                continue
            anchor = matched_row[max(prev)]
        tpl = anchor if is_detail(anchor) else next(
            (j for j in range(anchor + 1, len(t.rows)) if is_detail(j)), None)
        if tpl is None:
            continue
        a, b = t.row_spans[tpl]
        raw = doc.raw_span(a, b)
        cols = [c.col for c in t.rows[tpl]]
        pri = x.get('pri') or 0
        label = labels.get(norm(x['name']), x['name'])
        content = {0: html_escape(label), sub_col: fmt_amount(x['cur'], 0)}
        if pri_sub is not None:
            content[pri_sub] = fmt_amount(pri, 0)
        it = iter(cols)
        new_row = re.sub(r'(<T[DE][^>]*>)(.*?)(</T[DE]>)',
                         lambda m: m.group(1) + content.get(next(it), '　') + m.group(3), raw, flags=re.S)
        new_row = re.sub(r'ACODE="[^"]*"', 'ACODE=""', new_row)
        pos = t.row_spans[anchor][1]
        nxt = t.row_spans[anchor + 1][0] if anchor + 1 < len(t.row_spans) else pos
        sep = doc.text[pos:nxt] if nxt > pos else '\n'
        anchor_lab = next((c.text for c in t.rows[anchor] if c.col == 0), '')
        out.append({'table_id': code, 'table_name': '연결' + title,
                    'row': x['name'] if label == x['name'] else f"{x['name']} → {label}", 'col': '줄 추가',
                    'old': '', 'new': fmt_amount(x['cur'], 0), 'raw': x['cur'], 'status': 'changed',
                    'review': False, 'sheet': '보고용 재무제표', 'dsd_table': t.index,
                    'expr': f'“{anchor_lab}” 아래에 추가',
                    'message': '틀 DSD 에 없는 줄 — 추가합니다 (전기 칸: 시스템 전기 값, 없으면 -)',
                    '_insert': (pos, sep + new_row)})
    return out

