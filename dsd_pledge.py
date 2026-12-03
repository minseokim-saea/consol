"""DART 보고서 주석 13.12 담보제공자산 — 표의 줄 전체를 주석합산 L4 9-1 담보자산으로 다시 만든다.

표에 합계 줄이 없고 담보제공처·종류 구성이 해마다 바뀌어, 줄 이름으로 맞추지 않고 통째로 새로 쓴다.
  부동산·기계장치·유가증권 : 담보제공처별 한 줄
  예금 / 지분증권 / 재고자산 : 종류별 한 줄 (담보제공처가 여럿이면 금액이 가장 큰 곳 + ' 외')
  통화가 다르면 줄을 나눈다. 원화 백만원, USD 1달러, 그 밖의 통화 백만 단위.
  담보제공처가 그룹 회사인 줄은 연결 안의 담보라 뺀다.
"""
from __future__ import annotations

import html
import re

from dsd_engine import DSDDocument, fmt_amount

_FIXED = (('토지', r'토지|\bland\b|공장용지|공장부지'), ('건물', r'건물|building|warehouse'), ('구축물', r'구축물'),
          ('기계장치', r'기계|machinery'), ('비품', r'비품|equipment'), ('투자부동산', r'투자부동산'),
          ('유형자산', r'유형자산'), ('부동산', r'(?<!투자)부동산'))
_SECURITY = r'유가증권|투자주식'
_POOLED = (('예금', r'예금|예적금|금융상품'), ('지분증권 등', r'FVPL|FVOCI|매도가능|출자금|지분증권'),
           ('재고자산', r'재고|원재료|제품|^11206\d\d'))


def _asset(row):
    """담보자산 → (모으는 종류 또는 '', 종류 이름들)"""
    s = str(row.get('담보자산') or '')
    kinds = [k for k, p in _FIXED if re.search(p, s, re.I)]
    if re.search(_SECURITY, s):
        kinds.append('유가증권')
    if kinds:
        # '공장용지부동산'·'유형자산 (토지,건물,기계장치)' 은 구체적인 이름만
        return '', [k for k in kinds if k not in ('유형자산', '부동산')] or kinds
    s += ' ' + str(row.get('description') or '')
    return next((k for k, p in _POOLED if re.search(p, s, re.I)), ''), [str(row.get('담보자산') or '').strip() or '기타']


def _creditor(name, names):
    """'주식회사 하나은행'·'한국산업은행외6' → (표시 이름, 여러 곳인지)"""
    s = re.sub(r'주식회사|㈜|\(주\)', '', str(name or '')).strip()
    m = re.search(r'\s*(외\s*\d*|등(\s*\d+개.*)?)$', s)
    s = s[:m.start()].strip() if m else s
    return next((v for k, v in names.items() if k in s), s), bool(m)


def plan_pledged(doc: DSDDocument, sheets, conf: dict) -> list[dict]:
    from dsd_builder import is_group_company
    base = dict(table_id=conf.get('id', ''), table_name=conf.get('name', ''), row='표 전체', col='담보금액', old='',
                new='', raw=None, status='error', review=False, message='', sheet=conf['sheet'],
                expr='담보제공처·자산 종류·통화별 합계')
    t = doc.find_table(conf['anchor'], int(conf.get('nth', 1)), conf.get('caption', ''))
    heads = [re.sub(r'\s', '', h) for _c, h in sorted(t.col_headers().items())] if t is not None else []
    if heads != ['담보제공처', '담보자산의종류', '담보금액']:
        return [dict(base, message='DSD 에서 담보제공자산 표를 찾지 못함')]
    sd = sheets.get(conf['sheet'])
    rows = [r for r in (sd.rows if sd else []) if isinstance(r.get('담보금액(로컬)'), (int, float)) and r['담보금액(로컬)']]
    if not rows:
        return [dict(base, message='주석합산 담보자산 자료가 없어 채우지 않음 — 틀의 표가 그대로 남음')]
    groups, dropped = {}, []
    for r in rows:
        if is_group_company(r.get('채권자/저당권자'), getattr(sheets, 'group_keys', ())):
            dropped.append(r)
            continue
        pool, kinds = _asset(r)
        name, many = _creditor(r.get('채권자/저당권자'), conf.get('creditors') or {})
        cur = str(r.get('통화') or 'KRW').strip().upper()
        sec = kinds == ['유가증권']
        g = groups.setdefault((pool or name, sec, cur), {'cur': cur, 'pool': pool, 'sec': sec, 'kinds': [],
                                                        'by': {}, 'many': False, 'amt': 0.0, 'krw': 0.0})
        g['many'] |= many
        g['kinds'] += [k for k in kinds if k not in g['kinds']]
        g['by'][name] = g['by'].get(name, 0) + r['담보금액(로컬)']
        g['amt'] += r['담보금액(로컬)']
        g['krw'] += r.get('krw환산') or 0
    order = [k for k, _p in _FIXED] + ['유가증권']

    def line(g):
        top = max(g['by'], key=lambda k: g['by'][k])
        who = top + (' 외' if g['many'] or len(g['by']) > 1 else '')
        plain = [k for k in g['kinds'] if k not in ('유형자산', '부동산')]       # 구체적인 이름이 있으면 '유형자산' 은 ' 등' 으로
        kind = g['pool'] or (', '.join(sorted(plain or g['kinds'], key=lambda k: order.index(k) if k in order else 99))
                             + (' 등' if plain and len(plain) < len(g['kinds']) else ''))
        kind += '(*1)' if g['sec'] else ''
        unit = 1 if g['cur'] == 'USD' else 1000000
        return who, kind, ('' if g['cur'] == 'KRW' else g['cur'] + ' ') + fmt_amount(g['amt'] / unit, 0)

    gs = sorted(groups.values(), key=lambda g: (g['cur'] != 'KRW', bool(g['pool']), not g['sec'], -g['krw'], -g['amt']))
    lines = [line(g) for g in gs]
    old = [tuple(c.text.strip() for c in r) for r in t.body_rows()]
    body = t.body_rows()
    idx = [i for i, r in enumerate(t.rows) if any(r is b for b in body)]
    spans = [t.row_spans[i] for i in idx]
    sep = doc.text[spans[0][1]:spans[1][0]] if len(spans) > 1 else '\r\n\r\n'
    tpl = re.sub(r'HEIGHT="46"', 'HEIGHT="23"', doc.raw_span(*spans[0]))

    def row_xml(vals):
        it = iter(vals)
        return re.sub(r'(<TD[^>]*>)(.*?)(</TD>)', lambda m: m.group(1) + html.escape(next(it), quote=False) + m.group(3),
                      tpl, flags=re.S)

    msg = ('표의 줄 전체를 새로 씁니다: ' + ' / '.join(' · '.join(x) for x in lines)
           + '. 표 아래 (*1) 담보 주식수 설명은 직접 확인')
    if dropped:
        msg += '. 담보제공처가 그룹 회사라 뺀 줄: ' + ', '.join(
            f"{r.get('회사')} → {r.get('채권자/저당권자')} {fmt_amount(r['담보금액(로컬)'] / 1e6, 0)}백만" for r in dropped)
    out = [dict(base, old=f'{len(old)}줄', new=f'{len(lines)}줄', raw=sum(g['krw'] for g in gs), message=msg,
                status='ok' if old == lines else 'changed', dsd_table=t.index,
                _span=(spans[0][0], spans[-1][1]), _raw=sep.join(row_xml(x) for x in lines))]
    # 표 위의 단위 글자
    unit = ', '.join(['백만원'] + [c if c == 'USD' else f'백만{c}' for c in
                                  sorted({g['cur'] for g in gs} - {'KRW'}, key=lambda c: (c != 'USD', c))])
    a = max(doc.text.rfind('(단위', 0, spans[0][0]), 0)
    m = re.compile(r'\(단위[^)<]*\)').match(doc.text, a)
    if m and spans[0][0] - a < 2500:
        new = f'(단위: {unit})'
        out.append(dict(base, row='단위', col='', old=m.group(0), new=new, expr='표에 쓰인 통화', sheet='',
                        status='ok' if m.group(0) == new else 'changed', dsd_table=t.index, _span=m.span()))
    return out
