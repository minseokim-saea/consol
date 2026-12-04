"""DART 보고서 주석 10.1 차입금 내역 — 단기차입금·사채·장기차입금 (당기 이자율·장부금액).

collect()         : 연결정산표·주석합산 L1/L2·연결조정분개에서 값 묶음을 만든다 (원)
plan_borrowings() : 값 묶음으로 DSD 표의 칸을 채울 계획을 만든다
plan_maturity()   : 부채성 금융상품 만기분석 (당기) 표 — 주석합산 L2 만기분석 합계표의 제3자 금액
"""
from __future__ import annotations

import re

from dsd_engine import DSDDocument, fmt_amount, parse_amount
from dsd_fs import _lab_key, _ppe_item, _sys_value, _unit_of, html_escape

# 단기차입금 — 연결정산표 계정
SHORT_CODES = {'trade': '2100202', 'usance': '2100203', 'general': '2100204', 'material': '2100205'}
LT_CURRENT, LT_NONCURRENT = '2100201', '2200101'
BOND_CURRENT, BOND_NONCURRENT = '21003', '22002'          # 사채 + 사채할인발행차금 (앞자리)
HYBRID_DEBIT = '3200199'                                  # 신종자본증권 재분류 분개: 기타자본잉여금 / 장기차입금


# ── 이자율 ───────────────────────────────────────────────
def _pct(v) -> str:
    return '0%' if abs(v) < 0.00005 else f'{v:.2f}%'


def rate_text(rates) -> str:
    """패키지 이자율 입력값들 → '최저~최고'. 0.0399·'0.0399'·'4.09~4.20%' 를 읽고, SOFR 가산금리는
    고정금리가 하나도 없을 때만 'SOFR(3M)+1.45%~1.60%' 로 쓴다. 읽을 값이 없으면 ''."""
    fixed, spread = [], []
    for raw in rates:
        if raw is None or str(raw).strip() == '':
            continue
        s = str(raw).upper()
        if 'SOFR' in s:
            spread += [float(x) for x in re.findall(r'\d+(?:\.\d+)?', re.sub(r'\d+\s*M\b', '', s))]
            continue
        nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?(?:E-?\d+)?', s)]
        if '%' not in s:
            nums = [x * 100 if x < 1 else x for x in nums]
        fixed += nums
    vals, head = (fixed, '') if fixed else (spread, 'SOFR(3M)+')
    if not vals:
        return ''
    lo, hi = _pct(min(vals)), _pct(max(vals))
    return head + (lo if lo == hi else f'{lo}~{hi}')


def _same_rate(a, b) -> bool:
    def k(s):
        s = re.sub(r'\(3M\)', '', str(s).upper())
        return 'SOFR' in s, [round(float(x), 2) for x in re.findall(r'\d+(?:\.\d+)?', s)]
    return bool(k(a)[1]) and k(a) == k(b)


# ── 값 모으기 ─────────────────────────────────────────────
def collect(consol_rows, l1, l2_long, l2_bonds, journal, conf) -> dict:
    """반환: {'amounts': {키: 원}, 'rates': {키: 글자}, 'errors': [..]}
    L1·L2 가 연결정산표와 크게 다르면(주석 시트가 덜 들어온 기간) 세부 금액은 None, 이자율은 '' — 채우지 않는다."""
    final = {str(r.get('code') or '').strip(): float(r.get('final') or 0) for r in consol_rows or []}
    errors = []

    def third(r, key):
        return '연결범위' not in str(r.get(key) or '')

    def pre(p):
        return sum(v for c, v in final.items() if c.startswith(p) and len(c) == 7)

    amt = {k: final.get(c, 0.0) for k, c in SHORT_CODES.items()}
    rates = {}
    cats = {str(c.get('code') or '').strip(): c for c in (l1 or {}).get('categories') or []}
    for k, code in SHORT_CODES.items():
        rows = [r for r in (cats.get(code) or {}).get('rows') or [] if third(r, 'creditor_type') and abs(r['krw']) >= 1]
        rates[k] = rate_text(r.get('rate') for r in rows)
        s = sum(r['krw'] for r in rows)
        if abs(s - amt[k]) >= 1000:
            part = abs(s - amt[k]) > 0.01 * abs(amt[k])
            errors.append(f"{conf['labels'][k]}: L1 제3자 합계가 연결정산표와 {s - amt[k]:,.0f}원 다릅니다 "
                          f"(금액은 연결정산표{', 이자율은 채우지 않음' if part else ''}).")
            if part:
                rates[k] = ''

    # 사채 — L2 사채 종류별. 무보증 외(유동화·보증)는 보증 사모사채
    amt['bond_cur'], amt['bond_non'] = pre(BOND_CURRENT), pre(BOND_NONCURRENT)
    brows = [r for r in (l2_bonds or {}).get('rows') or [] if abs(r['krw_total']) >= 1]
    plain = [r for r in brows if '무보증' in str(r.get('type1') or '')]
    guar = [r for r in brows if r not in plain]
    amt['bond_guar'] = sum(r['krw_total'] for r in guar)
    rates['bond_plain'], rates['bond_guar'] = (rate_text(r.get('rate') for r in x) for x in (plain, guar))
    d = sum(r['krw_total'] for r in brows) - amt['bond_cur'] - amt['bond_non']
    if abs(d) > 0.01 * abs(amt['bond_cur'] + amt['bond_non']):
        errors.append(f'사채: L2 합계가 연결정산표와 {d:,.0f}원 달라 종류별 금액을 채우지 않았습니다.')
        amt['bond_guar'] = None
    elif abs(d) >= 1000:
        errors.append(f'사채: L2 합계가 연결정산표와 {d:,.0f}원 다릅니다 (차이는 무보증 사모사채에 포함).')

    # 장기차입금 — 신종자본증권은 연결조정분개, 사채는 L2 차입처 이름, 나머지가 일반차입금
    amt['lt_cur'], amt['lt_non'] = final.get(LT_CURRENT, 0.0), final.get(LT_NONCURRENT, 0.0)
    amt['hybrid'] = sum(float(e.get('credit_amt') or 0) for e in (journal or {}).get('adjustment_entries') or []
                        if str(e.get('debit_code') or '').strip() == HYBRID_DEBIT
                        and str(e.get('credit_code') or '').strip() == LT_NONCURRENT)
    lrows = [r for r in (l2_long or {}).get('rows') or [] if third(r, 'type1') and abs(r['krw_total']) >= 1]
    names = [re.sub(r'\s', '', x) for x in conf.get('lt_bond_lenders') or []]
    bond = [r for r in lrows if any(n in re.sub(r'\s', '', str(r.get('type2') or '')) for n in names)]
    amt['lt_bond'] = sum(r['krw_total'] for r in bond)
    rates['lt_bond'] = rate_text(r.get('rate') for r in bond)
    rates['lt_general'] = rate_text(r.get('rate') for r in lrows if r not in bond)
    d = sum(r['krw_total'] for r in lrows) + amt['hybrid'] - amt['lt_cur'] - amt['lt_non']
    if abs(d) > 0.05 * abs(amt['lt_cur'] + amt['lt_non']):
        errors.append(f'장기차입금: L2 제3자 합계가 연결정산표와 {d:,.0f}원 달라 일반차입금·사채를 채우지 않았습니다.')
        amt['lt_bond'] = None
    for x, nm in ((l1, 'L1 단기차입금'), (l2_long, 'L2 장기차입금'), (l2_bonds, 'L2 사채')):
        if not x:
            errors.append(f'주석합산 {nm} 자료를 읽지 못했습니다.')
    return {'amounts': amt, 'rates': rates, 'errors': errors}


# ── DSD 표 채우기 ─────────────────────────────────────────
def plan_borrowings(doc: DSDDocument, data: dict, conf: dict, carry: bool = False) -> list[dict]:
    """conf (dsd_fs_mapping.json borrowings):
      groups  : {구분: {DSD 행 문구: 키}},  lenders : {키: 차입처 글자},  labels : {키: 새 줄 이름}
    carry: 틀이 작년 DSD — 전기 열 = 틀의 당기 장부금액 (이월 기능은 머리글이 두 줄인 이 표를 다루지 못한다).
    합계·소계는 표 단위로 반올림한 줄의 합, 일반(장기)차입금·무보증 사모사채 = 소계 − 다른 줄."""
    base = {'table_id': conf.get('id', '10.1'), 'table_name': conf.get('name', '차입금 내역'), 'review': False,
            'sheet': '연결정산표 · 주석합산 L1/L2', 'message': ''}

    def err(msg):
        return dict(base, row='', col='', old='', new='', raw=None, status='error', expr='', message=msg)

    if data.get('error'):
        return [err(data['error'])]
    t = doc.find_table(conf['anchor'], 1, conf.get('caption', ''))
    heads = t.col_headers() if t is not None else {}
    ci = {k: next((c for c, h in heads.items() if _lab_key(h).split('/')[-1] == _lab_key(v)), None)
          for k, v in (('lender', '차입처'), ('rate', '이자율'), ('amt', '장부금액'), ('prior', '전기'))}
    if t is None or ci['amt'] is None or ci['rate'] is None:
        return [err('DSD 에서 차입금 내역 표를 찾지 못함')]
    unit = _unit_of(t)
    A, rates = data['amounts'], data.get('rates') or {}

    def rnd(x):
        return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)

    v = {k: None if x is None else rnd(x) for k, x in A.items()}
    v['short_total'] = v['trade'] + v['usance'] + v['general'] + v['material']
    v['bond_sub'] = v['bond_cur'] + v['bond_non']
    v['bond_plain'] = None if v['bond_guar'] is None else v['bond_sub'] - v['bond_guar']
    v['bond_less'], v['bond_total'] = -v['bond_cur'], v['bond_non']
    v['lt_sub'] = v['lt_cur'] + v['lt_non']
    v['lt_general'] = None if v['lt_bond'] is None else v['lt_sub'] - v['lt_bond'] - v['hybrid']
    v['lt_less'], v['lt_total'] = -v['lt_cur'], v['lt_non']
    exprs = conf.get('exprs') or {}
    out = [err(e) for e in data.get('errors') or []]
    groups = {_lab_key(g): {_lab_key(k): x for k, x in rows.items()} for g, rows in conf['groups'].items()}

    def text_item(lab, r, c, new, expr, same=None):
        cell = t.cell_at(r, c) if c is not None else None
        if cell is None or not new:
            return
        ok = cell.text.strip() == new or bool(same and same(cell.text, new))
        out.append(dict(base, row=lab, col=heads.get(c, ''), old=cell.text, new=cell.text if ok else new, raw=None,
                        expr=expr, dsd_table=t.index, _cell=cell, _text=True, status='ok' if ok else 'changed'))

    body, group = [], ''
    for r in t.body_rows():
        g = next((c for c in r if c.col == 0), None)
        if g is not None and g.text.strip():
            group = _lab_key(g.text)
        lab = next((c.text.strip() for c in r if c.col == 1), '')
        body.append((r, g, group, lab, (groups.get(group) or {}).get(_lab_key(lab))))
    have = {x[4] for x in body}
    # 보증 사모사채 줄이 없고 유동화 사모사채 줄만 있는 틀
    guar_key = 'bond_guar' if 'bond_guar' in have else 'bond_abs'
    v[guar_key] = v['bond_guar']
    rates = dict(rates, bond_abs=rates.get('bond_guar', ''))
    if guar_key == 'bond_guar':
        v['bond_abs'] = 0
    seen, empty = set(), set()                            # empty: 당기·전기가 모두 0 인 세부 줄
    for r, _g, group, lab, key in body:
        name = f'{group} · {lab}'
        old = t.cell_at(r, ci['amt'])
        src = old if carry else t.cell_at(r, ci['prior'])
        was = src.text.strip() if src is not None else None
        if carry and old is not None:
            text_item(name, r, ci['prior'], old.text.strip() or '-', '틀의 당기 장부금액 = 전기')
        if key is None:
            if lab:
                out.append(dict(err('매핑에 없는 줄 — 직접 확인'), row=name))
            continue
        dup = key in seen                                 # 같은 이름 줄이 또 있으면 첫 줄에만
        seen.add(key)
        val = v[key] if not dup or v[key] is None else 0
        if val is None:
            out.append(dict(err('L1·L2 자료가 부족해 채우지 않음 — 직접 입력'), row=name, col=heads.get(ci['amt'], '')))
            continue
        out.append(_ppe_item(base, t, r, ci['amt'], heads, name, val, val * unit,
                             '같은 이름의 앞 줄에 합산' if dup else exprs.get(key, '')))
        if not val and was in ('', '-', '0') and (key in (conf.get('labels') or {}) or key == 'bond_abs'):
            empty.add(id(r))
        if key in (conf.get('lenders') or {}) and val:
            text_item(name, r, ci['lender'], conf['lenders'][key], '차입처 (dsd_fs_mapping.json)')
        if key in (conf.get('labels') or {}) or key == 'bond_abs':
            text_item(name, r, ci['rate'], rates.get(key, '') if val else '-', 'L1·L2 제3자 이자율 최저~최고', _same_rate)
    # 틀에 없는 줄 (금액이 있을 때) — 그 구분의 소계·합계 위에 추가하고 구분 칸의 세로 병합을 늘린다
    rows_idx = {id(r): i for i, r in enumerate(t.rows)}
    for g, rows in groups.items():
        miss = [k for k in rows.values() if k in (conf.get('labels') or {}) and k not in have and v.get(k)
                and not (k == 'bond_guar' and 'bond_abs' in have)]
        mine = [x for x in body if x[2] == g]
        det = [x for x in mine if x[4] in (conf.get('labels') or {}) or x[4] == 'bond_abs']
        tpl = next((x for x in reversed(det) if x[1] is None), None)
        gcell = next((x[1] for x in mine if x[1] is not None), None)
        span = doc.cell_tag_attr_span(gcell, 'ROWSPAN') if gcell is not None else None
        if span is not None:
            out += _delete_rows(doc, t, base, mine, empty, gcell, span, rows_idx)
        if not miss:
            continue
        if tpl is None or span is None:
            out += [dict(err('틀에 줄이 없어 추가하지 못함 — 직접 입력'), row=f"{g} · {conf['labels'][k]}",
                         new=fmt_amount(v[k], 0)) for k in miss]
            continue
        i = rows_idx[id(tpl[0])]
        a, b = t.row_spans[i]
        sep = doc.text[b:t.row_spans[i + 1][0]]
        xml = ''
        for k in miss:
            content = {1: html_escape(conf['labels'][k]), ci['lender']: html_escape((conf.get('lenders') or {}).get(k, '-')),
                       ci['rate']: html_escape(rates.get(k) or (conf.get('rates') or {}).get(k, '-')),
                       ci['amt']: fmt_amount(v[k], 0)}
            it = iter([c.col for c in tpl[0]])
            row = re.sub(r'(<T[DE][^>]*>)(.*?)(</T[DE]>)',
                         lambda x: x.group(1) + content.get(next(it), '-') + x.group(3), doc.raw_span(a, b), flags=re.S)
            xml += sep + re.sub(r'ACODE="[^"]*"', 'ACODE=""', row)
        out.append(dict(base, row=f"{g} · {', '.join(conf['labels'][k] for k in miss)}", col='줄 추가', old='',
                        new=', '.join(fmt_amount(v[k], 0) for k in miss), raw=sum(A.get(k, 0) for k in miss),
                        status='changed', expr=', '.join(exprs.get(k, '') for k in miss), dsd_table=t.index,
                        message='틀 DSD 에 없는 줄 — 추가합니다 (전기 칸은 - : 전기 재분류가 있으면 직접 입력)',
                        _insert=(b, xml), _rowspan=(*span, len(miss))))
    return out


def _delete_rows(doc, t, base, mine, empty, gcell, span, rows_idx) -> list[dict]:
    """당기·전기가 모두 '-' 인 줄을 지우고 구분 칸의 세로 병합을 줄인다.
    구분 칸이 있는 첫 줄은 구분 칸을 남기고 다음 남는 줄의 칸을 이어 붙인다."""
    dead = [x for x in mine if id(x[0]) in empty]
    lead = []
    for x in mine:
        if id(x[0]) not in empty:
            break
        lead.append(x)
    if len(lead) == len(mine):
        return []

    def item(rows, a, b):
        return dict(base, row=f"{rows[0][2]} · {', '.join(x[3] for x in rows)}", col='줄 삭제', old='-', new='(줄 삭제)',
                    raw=None, status='changed', expr="당기·전기 모두 '-'", dsd_table=t.index,
                    message="당기와 전기가 모두 '-' 라 줄을 지웁니다", _delete=(a, b), _rowspan=(*span, -len(rows)))

    out = []
    if lead:
        a = doc.text.index('>', gcell.inner_end) + 1                  # 구분 칸 </TD> 다음
        nxt = t.row_spans[rows_idx[id(mine[len(lead)][0])]][0]
        out.append(item(lead, a, nxt + re.search(r'<T[DEHU][ >]', doc.text[nxt:]).start()))
    for x in dead[len(lead):]:
        i = rows_idx[id(x[0])]
        out.append(item([x], t.row_spans[i - 1][1], t.row_spans[i][1]))
    return out


# ── 부채성 금융상품 만기분석 ────────────────────────────────
def plan_maturity(doc: DSDDocument, report: dict, conf: dict) -> list[dict]:
    """(당기) 표를 채운다. (전기) 표는 이월이 표째로 옮긴다.
    report['MATURITY'] = {'rows': 제3자 계정별 [{account, krw_within_1y, …}], 'errors': [...]}
      rows    : {DSD 행: 합계표 계정} — 제3자 만기 구간별 금액
      fs_rows : {DSD 행: 'BS:줄이름'} — 합계표에 없는 계정, 재무상태표 유동 금액을 첫 구간에
      guar_row: 지급보증충당부채 — report['GUAR103'] (글로벌세아 개별 2100709 + 연결조정) 전액을 첫 구간에
      그 밖의 행 : 출처가 없어, 틀이 작년 DSD 면 빈칸으로 두고 직접 쓴다
    합계 열 = 천원으로 반올림한 구간들의 합."""
    data, carry = report['MATURITY'], bool(report.get('_carry'))
    base = {'table_id': conf.get('id', ''), 'table_name': conf.get('name', ''), 'review': False,
            'sheet': '주석합산 L2 만기분석 합계 (제3자)', 'message': ''}

    def err(msg, row=''):
        return dict(base, row=row, col='', old='', new='', raw=None, status='error', expr='', message=msg)

    t = doc.find_table(conf['anchor'], 1, conf.get('caption', ''))
    heads = t.col_headers() if t is not None else {}
    by = {_lab_key(h): c for c, h in heads.items() if c}
    cols = [(by.get(_lab_key(h)), k) for h, k in conf['cols'].items()]
    tot = by.get(_lab_key(conf['total']))
    if t is None or tot is None or any(c is None for c, _k in cols):
        return [err('DSD 에서 만기분석 (당기) 표 또는 만기 구간 열을 찾지 못함')]
    unit = _unit_of(t)
    out = [err(e) for e in data.get('errors') or []]
    vals = {r['account']: r for r in data.get('rows') or []}
    # 주석 시트가 덜 들어온 기간 — 차입금·사채가 연결정산표와 크게(10% 초과) 다르면 패키지에서 오는 줄은 채우지 않는다
    A = (report.get('BORROW') or {}).get('amounts') or {}
    book = {'차입금': ('trade', 'usance', 'general', 'material', 'lt_cur', 'lt_non'), '사채': ('bond_cur', 'bond_non')}
    skip = {}
    for acct, keys in book.items():
        b, v = sum(A.get(k) or 0 for k in keys), float((vals.get(acct) or {}).get('krw_total') or 0)
        if A and abs(v - b) > 0.1 * abs(b):
            skip[acct] = f'L2 만기분석 제3자 합계가 연결정산표와 {v - b:,.0f}원 달라 채우지 않음 — 직접 입력'
    if skip:                                              # 나머지 계정도 일부 회사 금액뿐이다
        skip = {a: skip.get(a) or '주석 L2 만기분석이 덜 들어온 기간이라 채우지 않음 — 직접 입력'
                for a in conf['rows'].values()}
    rows = {_lab_key(k): v for k, v in conf['rows'].items()}
    fs_rows = {_lab_key(k): v for k, v in (conf.get('fs_rows') or {}).items()}
    guar, g = _lab_key(conf.get('guar_row') or ''), report.get('GUAR103') or {}
    seen = set()
    for r in t.body_rows():
        lab = next((c.text.strip() for c in r if c.col == 0), '')
        k, why, v, b, expr = _lab_key(lab), '', None, base, ''
        if not lab:
            continue
        seen.add(k)
        if k in rows:
            why = skip.get(rows[k], '') if vals else 'L2 만기분석 자료가 없어 채우지 않음 — 직접 입력'
            v, expr = vals.get(rows[k]) or {}, f'제3자 {rows[k]}'
        elif k in fs_rows:
            b, expr = dict(base, sheet='보고용 재무제표'), fs_rows[k]
            try:
                v = {cols[0][1]: _sys_value(report, fs_rows[k])}
            except KeyError as e:
                why = str(e.args[0])
        elif guar and k == guar:
            if g.get('amount') is None:
                why = (g.get('error') or '지급보증충당부채 자료가 없음') + ' — 직접 입력'
            else:
                v = {cols[0][1]: g['amount']}
                expr = (f"글로벌세아 개별 2100709 {g['own']:,.0f} + 연결조정 {g['adj']:,.0f}"
                        + (f" (다른 회사 몫 조정 {sum(g['skipped']):,.0f} 제외)" if g.get('skipped') else ''))
                b = dict(base, sheet='연결정산표')
        else:
            why = '시스템에 출처가 없는 줄 — 직접 입력'
        if why:
            out.append(err(why, lab))
            for c in ([c for c, _k in cols] + [tot]) if carry else []:
                cell = t.cell_at(r, c)
                if cell is not None:
                    out.append(dict(b, row=lab, col=heads[c], old=cell.text, new='', raw=None, sheet='',
                                    expr='빈칸 — 직접 입력', dsd_table=t.index, _cell=cell, _text=True,
                                    status='ok' if not cell.text.strip() else 'changed'))
            continue
        total = 0
        for c, key in cols:
            raw = float(v.get(key) or 0)
            n = int(abs(raw) / unit + 0.5) * (1 if raw >= 0 else -1)
            total += n
            out.append(_ppe_item(b, t, r, c, heads, lab, n, raw, expr))
        out.append(_ppe_item(b, t, r, tot, heads, lab, total, total * unit, '만기 구간의 합'))
    out += [err('틀에 줄이 없어 채우지 못함 — 직접 입력', k) for k, a in conf['rows'].items()
            if _lab_key(k) not in seen and abs(float((vals.get(a) or {}).get('krw_total') or 0)) >= unit]
    if guar and guar not in seen and abs(float(g.get('amount') or 0)) >= unit:
        out.append(err('틀에 줄이 없어 채우지 못함 — 직접 입력', conf['guar_row']))
    return out
