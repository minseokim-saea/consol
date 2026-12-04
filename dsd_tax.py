"""DART 보고서 주석 18 법인세비용 — 주석합산 TX 시트 + 연결조정 + 손익계산서.

TX 시트는 회사별 패키지 값이라 연결조정이 빠져 있다. 시스템 숫자로 메운다 (fs['TAX18'] = app._tax18_adj).
  18.1 구성내역  : 법인세비용 = 손익계산서, 이연법인세 변동액 = 법인세비용 − 나머지 줄
  18.2 회계이익  : 세전이익·법인세비용 = 손익계산서, 유효세율 계산.
                  적용세율에 따른 법인세 = 패키지 합 + 세전이익 조정 × 20.9% (주석합산 TX-4 조정후와 같은 식),
                  실현가능성 없는 이연법인세변동 등 = 법인세비용 − 나머지 줄
  18.3 변동내역(당기) : 기말 = TX-1 계정별 합, 이연법인세 연결조정은 한 계정(conf adj_account)에 넣는다.
                  기초 = 틀의 기말(작년 틀일 때), 증감 = 기말 − 기초
  이월결손금 만기 : TX 5-1 — 줄 이름의 연도도 바꾼다
  18.4 상계전 총액 : 18.3 기말을 계정·유동/비유동별로 모아 (+)자산 / (−)부채
나머지 칸(당기법인세부담액·영구적차이·미인식 일시적차이 등)은 dsd_mapping.json 의 tables 가 채운다.

dsd_mapping.json 의 tax.change: adj_account = 이연법인세 연결조정을 넣는 계정, labels = {'구분:DSD 줄': TX-1 계정명},
  reclass = [{company(회사명 일부), from, to}] 그 회사의 TX-1 계정을 다른 줄로 옮김 (예: 쌍용건설의 이월결손금)

회사별로 TX 시트를 손익계산서·재무상태표와 비교해 다른 회사를 메모에 적는다 (_gaps). 법인세비용이 맞지 않는 회사가
절반을 넘으면 TX 시트가 이번 기간 자료가 아닌 것이라(분기 패키지는 TX 시트가 대부분 비어 있다) 18.3 기초(= 전기말)를 뺀 18번 칸을 모두 확인필요로 바꾼다.
"""
from __future__ import annotations

import html
import re

from dsd_engine import DSDDocument, fmt_amount, parse_amount


OPENING = '기초 = 전기말 (틀의 기말)'


def _lab(s) -> str:
    return re.sub(r'\(\*\d*\)|\s', '', str(s or ''))


def _rnd(x, unit=1000):
    return int(abs(x) / unit + 0.5) * (1 if x >= 0 else -1)


def _ns(s) -> str:
    return re.sub(r'\s', '', str(s or ''))


def _num(v) -> float:
    return float(v) if isinstance(v, (int, float)) else 0.0


def _sum(sheets, sheet, col) -> float:
    from dsd_builder import evaluate
    return evaluate(sheets, sheet, f'[{col}]')


def _gaps(sheets, conf: dict, fs: dict) -> dict:
    """회사별로 패키지 TX 시트와 손익계산서·재무상태표를 비교한다 (TAX18.pkg = {회사: [세전이익, 법인세비용, 이연법인세 순액]}).
    {'ebt'·'cost'·'dt': [(회사, 재무제표 − TX 원)] 1백만원 넘는 것만 큰 순서,
     'stale': 사유 — 법인세비용이 맞지 않는 회사가 절반을 넘으면 TX 시트가 이번 기간 자료가 아니다}"""
    out = {'ebt': [], 'cost': [], 'dt': [], 'stale': ''}
    pkg = {_ns(n): (n, v) for n, v in (((fs or {}).get('TAX18') or {}).get('pkg') or {}).items()}
    if not pkg:
        return out
    for i, (k, c, col) in enumerate((('ebt', 'recon', conf['recon']['pkg_ebt']), ('cost', 'cost', conf['cost']['pkg_cost']),
                                     ('dt', 'change', '기말(KRW)'))):
        sd, tx = sheets.get(conf[c]['sheet']), {}
        for r in sd.rows if sd else []:
            tx.setdefault(_ns(r.get('회사')), [str(r.get('회사') or '').strip(), 0.0])[1] += _num(r.get(_ns(col)))
        both = [((pkg.get(n) or tx[n])[0], _num(pkg[n][1][i]) if n in pkg else 0.0, tx[n][1] if n in tx else 0.0)
                for n in sorted(set(pkg) | set(tx))]
        out[k] = sorted(((n, a - b) for n, a, b in both if abs(a - b) > 1e6), key=lambda x: (-abs(x[1]), x[0]))
        active = sum(abs(a) > 1e6 or abs(b) > 1e6 for _n, a, b in both)
        if k == 'cost' and active and len(out[k]) > active / 2:
            out['stale'] = (f'패키지 TX 시트의 법인세비용이 손익계산서와 맞지 않는 회사가 {active}개 중 {len(out[k])}개 — '
                            'TX 시트가 이번 기간 자료로 작성됐는지 확인하세요')
    return out


def _who(stmt, gaps, n=3) -> str:
    if not gaps:
        return ''
    return (f' · {stmt}와 패키지 TX 시트가 다른 회사: ' + ', '.join(f'{c} {fmt_amount(x / 1000)}' for c, x in gaps[:n])
            + (f' 외 {len(gaps) - n}개사' if len(gaps) > n else ''))


class _Out:
    """한 표의 결과 목록"""

    def __init__(self, conf, t, sheet=''):
        self.t, self.sheet, self.items = t, sheet, []
        self.base = dict(table_id=conf.get('id', ''), table_name=conf.get('name', ''), col='', old='', new='', raw=None,
                         status='error', review=False, expr='', message='', sheet=sheet)
        if t is not None:
            self.base['dsd_table'] = t.index
            self.heads = t.col_headers()

    def err(self, msg, row=''):
        self.items.append(dict(self.base, row=row, message=msg))
        return self.items

    def row(self, label):
        return next((r for r in self.t.body_rows() if any(c.col == 0 and _lab(c.text) == _lab(label) for c in r)), None)

    def put(self, r, ci, val, expr, msg='', sheet=None, review=False, text=None, rename=None, row=None):
        """r 줄 ci 칸에 val(표 단위) 또는 text"""
        cell = self.t.cell_at(r, ci) if r is not None else None
        name = row or next((c.text.strip() for c in r or [] if c.col == 0), '')
        if cell is None:
            return self.err('행 또는 칸을 찾지 못함', name)
        new = fmt_amount(val) if text is None else text
        it = dict(self.base, row=name, col=self.heads.get(ci, ''), old=cell.text, new=new, expr=expr, message=msg,
                  raw=None if text is not None else val * 1000, review=review, _cell=cell,
                  sheet=self.sheet if sheet is None else sheet)
        if text is None:
            o, n = parse_amount(cell.text), parse_amount(new)
            same = o is not None and o == n
        else:
            it['_text'] = True
            same = cell.text.strip() == text
        it['status'] = 'ok' if same else 'changed'
        lab = next((c for c in r if c.col == 0), None)
        if rename and lab is not None and _lab(lab.text) != _lab(rename):
            it.update(_rename=(lab, rename), status='changed',
                      message=(msg + ' · ' if msg else '') + f'줄 이름도 바꿉니다: {lab.text.strip()} → {rename}')
        self.items.append(it)
        return self.items


def plan_tax(doc: DSDDocument, sheets, conf: dict, fs: dict | None, carry: bool, prev=()) -> list[dict]:
    """prev: 앞서 tables 로 채운 결과 — 18.1 (*) 의 단수차이 조정과 확인필요 표시에 쓴다."""
    _tie_equity(prev, sheets, conf)
    expiry = _plan_expiry(doc, sheets, conf['expiry'])
    adj = (fs or {}).get('TAX18') or {'error': '재무제표 채우기를 함께 선택해야 연결조정·손익계산서 금액을 반영할 수 있음'}
    if adj.get('error'):
        return [x for k in ('cost', 'recon', 'change', 'gross')
                for x in _Out(conf[k], None).err(adj['error'], '표 전체')] + expiry
    gaps = _gaps(sheets, conf, fs)
    from note_aggregate import tx_dt_corrections
    dt, gaps['dt'], fixed = tx_dt_corrections(adj, gaps['dt'])           # 패키지를 TX 시트에 맞추는 분개는 두 번 더하지 않는다
    fs = dict(fs, TAX18=dict(adj, dt=dt, fixed=fixed))
    items, close = _plan_change(doc, sheets, conf, fs, carry, gaps['dt'])
    out = (_plan_cost(doc, sheets, conf, fs, gaps['cost']) + _plan_recon(doc, sheets, conf, fs, gaps['ebt'])
           + items + expiry + _plan_gross(doc, conf['gross'], close))
    for it in [x for x in prev if x['table_id'].startswith('18')] + out if gaps['stale'] else ():
        if it['status'] != 'error' and it['expr'] != OPENING:          # 기초 = 전기말은 TX 시트와 상관없이 맞다
            it.update(review=True, message=gaps['stale'] + (f" · {it['message']}" if it['message'] else ''))
    return out


def _tie_equity(prev, sheets, conf):
    """18.1 (*) 표 줄의 합 = 18.1 '자본에 직접 부과되는…' 줄 — 1~2천원 단수차이를 마지막 줄에서 맞춘다."""
    c = conf['equity']
    rows = [x for x in prev if x['table_id'] == c['id'] and x['status'] != 'error']
    it = next((x for x in rows if _lab(x['row']) == _lab(c['last']) and (x.get('_insert') or x.get('_cell'))), None)
    if it is None:
        return
    try:
        gap = _rnd(_sum(sheets, conf['cost']['sheet'], c['total'])) - sum(parse_amount(x['new']) or 0 for x in rows)
    except KeyError:
        return
    if not gap or abs(gap) > len(rows):
        return
    old, it['new'] = it['new'], fmt_amount((parse_amount(it['new']) or 0) + gap)
    if it.get('_insert'):
        pos, xml = it['_insert']
        it['_insert'] = (pos, xml.replace(f'>{old}<', f">{it['new']}<", 1))
    else:
        it['status'] = 'ok' if parse_amount(it['old']) == parse_amount(it['new']) else 'changed'
    it['message'] += (' · ' if it['message'] else '') + f'단수차이 {fmt_amount(gap)} 조정 (줄의 합 = 18.1)'


def _table(doc, conf, sheet=''):
    o = _Out(conf, doc.find_table(conf['anchor'], 1, conf.get('caption', '')), sheet)
    if o.t is None:
        o.err('DSD 에서 표를 찾지 못함', '표 전체')
    elif '천원' not in _ns(o.t.caption):
        o.err('표 단위가 천원이 아니라 채우지 않음', '표 전체')
        o.t = None
    return o


# ─── 18.1 ────────────────────────────────────────────────────────────────

def _plan_cost(doc, sheets, conf, fs, gaps):
    from dsd_fs import _sys_value
    c = conf['cost']
    o = _table(doc, c, c['sheet'])
    if o.t is None:
        return o.items
    ci = o.t.find_col('당기')
    try:
        cost = _rnd(_sys_value(fs, conf['pl_cost']))
        rest = sum(_rnd(_sum(sheets, c['sheet'], x)) for x in c['others'])
        pkg = _sum(sheets, c['sheet'], c['pkg_change'])
    except KeyError as e:
        return o.err(str(e.args[0]), '표 전체')
    o.put(o.row(c['change']), ci, cost - rest, '법인세비용 − 나머지 줄', row=c['change'], sheet='역산',
          msg=f"패키지 합 {fmt_amount(pkg / 1000)} + 연결조정 {fmt_amount(_num(fs['TAX18'].get('cost')) / 1000)}"
              + _who('손익계산서', gaps))
    o.put(o.row(c['total']), ci, cost, conf['pl_cost'], row=c['total'], sheet='보고용 재무제표')
    return o.items


# ─── 18.2 ────────────────────────────────────────────────────────────────

def _plan_recon(doc, sheets, conf, fs, gaps):
    from dsd_fs import _sys_value
    from note_aggregate import TX4_ADJ_RATE
    c = conf['recon']
    o = _table(doc, c, c['sheet'])
    if o.t is None:
        return o.items
    ci = o.t.find_col('당기')
    try:
        cost, ebt = _rnd(_sys_value(fs, conf['pl_cost'])), _sys_value(fs, conf['pl_ebt'])
        rest = sum(_rnd(_sum(sheets, c['sheet'], x)) for x in c['others'])
        pkg_ebt, pkg_tax = _sum(sheets, c['sheet'], c['pkg_ebt']), _sum(sheets, c['sheet'], c['pkg_tax'])
    except KeyError as e:
        return o.err(str(e.args[0]), '표 전체')
    o.put(o.row(c['ebt']), ci, _rnd(ebt), conf['pl_ebt'], row=c['ebt'], sheet='보고용 재무제표',
          msg=f"패키지 합 {fmt_amount(pkg_ebt / 1000)} + 연결조정 {fmt_amount(_num(fs['TAX18'].get('ebt')) / 1000)}"
              + _who('손익계산서', gaps))
    tax = _rnd(pkg_tax + (ebt - pkg_ebt) * TX4_ADJ_RATE)
    o.put(o.row(c['tax']), ci, tax, '주석합산 Reconciliation 조정후 — 패키지 산출세액 합 + 세전이익 조정 × 20.9%', row=c['tax'],
          msg=f"패키지 합 {fmt_amount(pkg_tax / 1000)} + 조정 {fmt_amount((ebt - pkg_ebt) / 1000)} × {TX4_ADJ_RATE:.1%} (19% × 1.1)")
    o.put(o.row(c['unrealized']), ci, cost - tax - rest, '법인세비용 − 나머지 줄', row=c['unrealized'], sheet='역산',
          msg='적용세율에 따른 법인세와 함께 선택하세요')
    o.put(o.row(c['total']), ci, cost, conf['pl_cost'], row=c['total'], sheet='보고용 재무제표')
    r = next((r for r in o.t.body_rows() if any(x.col == 0 and _lab(x.text).startswith(c['rate']) for x in r)), None)
    if r is not None:
        ok = cost > 0 and ebt > 0
        o.put(r, ci, 0, '법인세비용 ÷ 세전이익', text=f'{cost * 1000 / ebt:.2%}' if ok else '-', sheet='계산',
              msg='' if ok else '세전이익 또는 법인세비용이 (−)라 의미 없음 → -')
    return o.items


# ─── 18.3 ────────────────────────────────────────────────────────────────

def _collect(sheets, conf, adj):
    """TX-1 → {계정: {'td': 기말 일시적차이, '유동': 기말 이연법인세, '비유동': …}} (원). 연결조정 포함."""
    sd = sheets.get(conf['sheet'])
    acc = {}
    for r in sd.rows if sd else []:
        name = str(r.get('계정명') or '').strip()
        for m in conf.get('reclass') or []:
            if m['company'] in str(r.get('회사') or '') and _lab(name) == _lab(m['from']):
                name = m['to']
        a = acc.setdefault(_lab(name), {'name': name, 'td': 0.0, '유동': 0.0, '비유동': 0.0})
        a['td'] += _num(r.get('기말일시적차이'))
        a['유동' if str(r.get('유동/비유동') or '').strip().lower() == 'current' else '비유동'] += _num(r.get('기말(KRW)'))
    if acc:
        a = acc.setdefault(_lab(conf['adj_account']), {'name': conf['adj_account'], 'td': 0.0, '유동': 0.0, '비유동': 0.0})
        for k in ('유동', '비유동'):
            a[k] += _num((adj.get('dt') or {}).get(k))
    return acc


def _plan_change(doc, sheets, conf, fs, carry, gaps):
    c, adj = conf['change'], fs['TAX18']
    o = _table(doc, c, c['sheet'])
    acc = _collect(sheets, c, adj)
    if o.t is None:
        return o.items, {}
    if not acc:
        return o.err('주석합산 TX-1 이연법인세 자료가 없어 채우지 않음', '표 전체'), {}
    t = o.t
    cols = [next((ci for ci, h in sorted(o.heads.items()) if g in h and h.split('/')[-1].startswith(k)), None)
            for g in ('누적일시적차이/', '이연법인세자산(부채)/') for k in ('기초', '당기증감', '기말')]
    if None in cols:
        return o.err('기초·증감·기말 열을 찾지 못함', '표 전체'), {}

    def val(r, ci):
        x = t.cell_at(r, ci)
        return (parse_amount(x.text) if x is not None else 0) or 0

    # 줄 → 계정
    lines, subs, total, sec = [], {}, None, ''
    for r in t.body_rows():
        lab = _lab(next((x.text for x in r if x.col == 0), ''))
        if lab[:1] in ('Ⅰ', 'Ⅱ'):
            sec = lab[0]
        elif lab.startswith('소계'):
            subs[sec] = r
        elif lab.startswith('합계'):
            total = r
        elif lab:
            key = _lab((c.get('labels') or {}).get(f'{sec}:{lab}', lab))
            lines.append([sec, key, r])
    if set(subs) != {'Ⅰ', 'Ⅱ'} or total is None:
        return o.err('Ⅰ·Ⅱ 소계 또는 합계 줄을 찾지 못함', '표 전체'), {}
    etc = {s: next((r for s2, k, r in reversed(lines) if s2 == s), None) for s in subs}     # 구분의 마지막 줄 = 기타
    known = {k for _s, k, _r in lines}
    dt = lambda a: a['유동'] + a['비유동']
    new_rows = [(('Ⅰ' if dt(a) >= 0 else 'Ⅱ'), k) for k, a in acc.items()
                if k not in known and (_rnd(a['td']) or _rnd(dt(a)))]
    close = {k: [_rnd(acc[k]['td']), _rnd(dt(acc[k]))] if k in acc else [0, 0]
             for k in [x[1] for x in lines] + [x[1] for x in new_rows]}
    # 이연법인세 단수차이는 마지막 줄(Ⅱ 기타)에 — 합계 = 전체 합을 반올림한 값 (18.4 순액과 맞도록)
    last = next(k for s, k, r in reversed(lines) if s == 'Ⅱ')
    close[last][1] += _rnd(sum(dt(a) for a in acc.values())) - sum(v[1] for v in close.values())

    src = {_lab(c['adj_account']): '이연법인세 연결조정 {} 을 이 줄에 포함 (누적일시적차이에는 없음)'.format(
        fmt_amount(sum(_num(x) for x in (adj.get('dt') or {}).values()) / 1000))
        + ''.join(f' · {n}의 패키지를 TX 시트에 맞추는 분개 {fmt_amount(x / 1000)} 은 제외' for n, x in adj.get('fixed') or [])}
    for m in c.get('reclass') or []:
        src[_lab(m['to'])] = f"{m['company']}의 '{m['from']}' 금액을 이 줄로 옮김"
    sums = {s: [0] * 6 for s in subs}

    def six(open_, cl):
        return [open_[0], cl[0] - open_[0], cl[0], open_[1], cl[1] - open_[1], cl[1]]

    def write(r, v, expr, msg=''):
        for i, ci in enumerate(cols):
            if i in (0, 3) and not carry:
                continue                                 # 같은 해 틀 — 기초는 이미 맞다
            o.put(r, ci, v[i], (OPENING if i in (0, 3) else '기말 − 기초' if i in (1, 4) else expr),
                  msg=msg if i == 5 else '', sheet='' if i in (0, 3) else None)

    def opening(r):
        return [val(r, cols[2]), val(r, cols[5])] if carry else [val(r, cols[0]), val(r, cols[3])]

    done = set()
    for s, k, r in lines:
        v = six(opening(r), [0, 0] if k in done else close[k])       # 같은 이름의 줄이 또 있으면 첫 줄에만
        done.add(k)
        sums[s] = [a + b for a, b in zip(sums[s], v)]
        write(r, v, 'TX-1 계정별 기말 합', src.get(k, ''))
        for s2, k2 in new_rows if r is etc[s] else ():
            if s2 != s:
                continue
            nv = six([0, 0], close[k2])
            sums[s] = [a + b for a, b in zip(sums[s], nv)]
            o.items.append(_insert_before(doc, o, r, acc[k2]['name'], dict(zip(cols, nv)), src.get(k2, '')))
    tot = [0] * 6
    for s, r in subs.items():
        op = opening(r)                                  # 소계·합계의 기초는 작년에 공시한 숫자 그대로
        v = six(op, [sums[s][2], sums[s][5]])
        tot = [a + b for a, b in zip(tot, v)]
        write(r, v, '위 줄의 합')
    try:
        from dsd_fs import _sys_value
        bs = sum(_sys_value(fs, x) for x in conf['bs_net'])
        gap = tot[5] - _rnd(bs)
        msg = '' if abs(gap) <= 2 else (f'재무상태표 이연법인세 순액 {fmt_amount(bs / 1000)} 과 {fmt_amount(gap)} 차이'
                                        + _who('재무상태표', gaps))
    except KeyError as e:
        msg = str(e.args[0])
    write(total, six(opening(total), [tot[2], tot[5]]), 'Ⅰ + Ⅱ', msg)
    return o.items, {'acc': acc, 'net': tot[5]}


def _insert_before(doc, o, r, name, vals, msg):
    """r 줄 위에 새 줄을 추가하는 결과 한 건"""
    t = o.t
    ri = next(i for i, x in enumerate(t.rows) if x is r)
    pa, pb = t.row_spans[ri - 1]
    a, b = t.row_spans[ri]
    cols = iter([x.col for x in r])

    def cell(m):
        ci = next(cols)
        return m.group(1) + (html.escape(name, quote=False) if ci == 0 else fmt_amount(vals.get(ci, 0))) + m.group(3)

    xml = re.sub(r'(<T[DE][^>]*>)(.*?)(</T[DE]>)', cell, doc.text[a:b], flags=re.S)
    xml = re.sub(r'ACODE="[^"]*"', 'ACODE=""', xml)
    ci = max(vals)
    return dict(o.base, row=name, col=o.heads.get(ci, ''), new=fmt_amount(vals[ci]), raw=vals[ci] * 1000, status='changed',
                expr='TX-1 계정별 기말 합', _insert=(pb, doc.text[pb:a] + xml),
                message='틀 DSD 에 없는 줄 — 추가합니다: '
                        + ' · '.join(f"{o.heads[k].split('/')[-1]} {fmt_amount(v)}" for k, v in vals.items())
                        + (f'. {msg}' if msg else ''))


# ─── 이월결손금 만기 ─────────────────────────────────────────────────────────

def _plan_expiry(doc, sheets, c):
    o = _table(doc, c, c['sheet'])
    if o.t is None:
        return o.items
    sd = sheets.get(c['sheet'])
    heads = [(h, m) for h, m in ((h, re.match(r'^(After\s*)?(\d{4})\s*\(KRW\)$', h)) for h in (sd.headers if sd else [])) if m]
    body = o.t.body_rows()
    if not heads or len(heads) != len(body) - 1 or not _lab(body[-1][0].text).startswith('합계'):
        return o.err(f'만기 줄 수가 패키지({len(heads)}개)와 달라 채우지 않음', '표 전체')
    year, first = str(sd.summary.get('결산기간') or '')[:4], heads[0][1].group(2)
    odd = year.isdigit() and int(first) != int(year) + 1
    msg = f'패키지의 첫 만기 연도({first})가 결산연도({year}) 다음 해가 아님 — 패키지 TX 시트의 연도를 확인하세요' if odd else ''
    ci, tot = max(o.heads), 0
    for r, (h, m) in zip(body, heads):
        v = _rnd(sum(_num(x.get(_ns(h))) for x in sd.rows))
        tot += v
        name = f"{m.group(2)}년" + (' 이후' if m.group(1) else '')
        o.put(r, ci, v, f'[{h}]', rename=name, row=name, review=odd, msg=msg)
    return o.put(body[-1], ci, tot, '위 줄의 합', review=odd, msg=msg)


# ─── 18.4 ────────────────────────────────────────────────────────────────

def _plan_gross(doc, c, close):
    o = _table(doc, c, '18.3 변동내역')
    if o.t is None:
        return o.items
    if not close:
        return o.err('18.3 이연법인세 기말을 구하지 못해 채우지 않음', '표 전체')
    v = {}
    for k in ('유동', '비유동'):
        xs = [a[k] for a in close['acc'].values()]
        v[k] = [_rnd(sum(x for x in xs if x > 0)), _rnd(sum(x for x in xs if x < 0))]
    v['비유동'][1] += close['net'] - sum(sum(x) for x in v.values())      # 단수차이 — 순액 = 18.3 합계
    for k, (a, l) in v.items():
        ci = o.t.find_col(f'당기말/{k}')
        for lab, x, e in ((c['asset'], a, '(+) 계정의 합'), (c['liab'], l, '(−) 계정의 합'), (c['total'], a + l, '자산 + 부채')):
            o.put(o.row(lab), ci, x, f'18.3 기말 {k} {e}', row=lab)
    return o.items
