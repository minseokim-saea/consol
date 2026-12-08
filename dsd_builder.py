"""주석합산 결과 → DART 감사보고서 DSD 채우기.

흐름
  1. 주석합산 전체 워크북(build_all_in_one_excel 결과)을 시트별 표로 읽는다 (NoteSheets).
  2. dsd_mapping.json 의 규칙대로 각 DSD 주석 표 칸의 값을 계산한다.
  3. 작년(또는 이전) DSD 를 틀로 삼아 해당 칸 텍스트만 바꿔 새 DSD 로 저장한다.

매핑 규칙 (dsd_mapping.json)
  tables[]:
    id       — 표시용 번호 (예: "11.2")
    name     — 표시용 이름
    anchor   — DSD 에서 표 바로 앞 문단에 들어 있는 문구 (공백 무시 부분일치)
    nth      — 같은 앵커 뒤 몇 번째 표인지 (기본 1)
    caption  — 단위표 문구로 추가 구분 (예: "(당기)") — 선택
    sheet    — 주석합산 시트명 (셀별로 덮어쓸 수 있음)
    paused   — true 면 이 표는 채우지 않는다 (규칙은 남겨 두고 잠시 끌 때. 보통 blank 에 빈칸 규칙을 함께 둔다)
    where    — 표 공통 필터 (셀별 where 와 AND)
    unit     — 나눌 단위 (기본 1000 = 천원)
    cells[]:
      row    — DSD 행 첫 칸 문구 (공백·(*1) 무시 일치). '|' 로 여러 문구 — 틀마다 이름이 다를 때 (앞에서부터 찾음)
      col    — DSD 열 머리글 (다단 머리글은 '당기말/유동' 처럼 / 로 연결, 끝부분만 써도 됨)
      expr   — 계산식. [열이름] = 데이터 행 합계, {요약라벨} = 시트 상단 요약값,
               숫자·+ - * / ( ) 사용 가능
      where  — 필터. '열=값' / '열~포함' / '열!=값', 여러 값은 '|', 여러 조건은 ';'
               '열!@그룹' = 그 열의 회사명이 그룹 회사(company_master + group_aliases)면 제외,
               '열@그룹' = 그룹 회사만 (연결조정으로 제거되는 내부 지분 등)
      sheet, unit, decimals — 선택
      insert — 틀에 이 행이 없고 금액이 있으면 여기 적은 행('|' 로 여러 문구) 아래에 줄을 추가한다.
               나머지 열은 '-'. 채우는 열이 하나인 표에만 쓴다
      rename — true 면 찾은 행의 문구를 row 의 첫 문구로 바꾼다
      round_rows — true 면 데이터 행마다 단위로 반올림한 뒤 합산
      sum_above  — true 면 expr 대신 표에서 이 행 위의 같은 열 값 합계 (이번에 채우는 칸은 새 값,
                   확인필요 칸과 채우지 않는 칸은 틀 값). 합계 행이 표 안의 행들과 맞는다.
  group_aliases — company_master 에 없는 그룹 회사 이름 (피투자회사명 표기가 다른 경우)
  sentences[] — 주석 문장 속 숫자 (표가 아닌 문단). {id, name, text, sheet, expr, unit}
      text — 문장 일부, 숫자 자리는 {N} (예: '투자부동산 중 토지의 공시지가는 {N}백만원'). 공백은 무시하고 찾는다.
             숫자가 여럿이면 {N2}·{N3}… (전기는 {P2}·{P3}…), '{$}' = 'USD' 또는 '$'.
      row — 미리보기에 보일 이름 (기본 text), label — 숫자가 여럿일 때 각 숫자의 이름
      values — {'N2': {expr, where, sheet, unit, label}} 번호 붙은 숫자의 계산식 (쓰지 않은 항목은 문장 공통값). where = 표 cells 와 같은 행 필터
      expr — 표 cells 와 같은 계산식, unit 으로 나눠 반올림 (예: 1000000 = 백만원). 음수·0 도 그대로 숫자로.
      fx — {expr, where, unit(기본 1000)} 문장 끝(text 바로 뒤)의 외화 문구 ' 및 USD 962천달러' 를 통화별 합으로 다시 쓴다.
           외화가 없으면 문구를 지우고, 틀에 문구가 없으면 넣는다. 원화 숫자의 where 에는 '통화=KRW' 를 넣어 둔다.
  tables[].by_name — 표 행을 시트 행과 이름으로 맞춰 채운다 (회사별 명세 표)
      key      — 시트의 이름 열 (예: '피투자회사명')
      cols     — {DSD 열: 계산식} (예: {'당기말/장부금액': '[장부가(KRW)]'})
      total    — 합계 행 문구 (기본 '합계') — 각 열 = 시트 행마다 단위 반올림한 값의 합
      aliases  — {DSD 행 문구: 시트 이름}
      pct      — {DSD 열: [시트 열, 소수점 자리]} 비율(0.2 → 20%) 열 — 시트에 값이 있을 때만
    DSD 행 이름이 시트에 없으면 그 열은 '-', 시트에만 있는 이름은 합계 행 위에 새 줄로 추가한다.
"""
from __future__ import annotations

import ast
import html as _html
import json
import operator
import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from dsd_engine import DSDDocument, fmt_amount, norm, parse_amount

MAPPING_FILE = Path(__file__).with_name('dsd_mapping.json')

_HDR_COLOR = '1F3864'
_TOTAL_COLOR = 'FFE699'


def _fill_rgb(cell):
    try:
        c = cell.fill.fgColor.rgb if cell.fill and cell.fill.fill_type else None
        return (c or '')[-6:].upper() if isinstance(c, str) else ''
    except Exception:
        return ''


def _key(s) -> str:
    return re.sub(r'\s+', '', str(s or ''))


@dataclass
class SheetData:
    name: str
    headers: list = field(default_factory=list)
    rows: list = field(default_factory=list)        # list[dict 정규화헤더 -> 값]
    summary: dict = field(default_factory=dict)     # 상단 '라벨 → 값'


class NoteSheets:
    """주석합산 전체 워크북을 시트별 (머리글, 데이터행, 요약값) 으로 읽는다."""

    def __init__(self, path):
        wb = load_workbook(str(path), data_only=True)
        self.sheets: dict[str, SheetData] = {}
        for ws in wb.worksheets:
            self.sheets[_key(ws.title)] = self._read(ws)
        wb.close()

    @staticmethod
    def _read(ws) -> SheetData:
        sd = SheetData(ws.title)
        grid = list(ws.iter_rows())
        hdr_idx = None
        for i, row in enumerate(grid):
            if sum(1 for c in row if c.value is not None and _fill_rgb(c) == _HDR_COLOR) >= 2:
                hdr_idx = i
                break
        if hdr_idx is None:  # 서식이 없으면 마지막 연속 블록의 첫 행을 머리글로
            blocks, start = [], None
            for i, row in enumerate(grid):
                filled = any(c.value is not None for c in row)
                if filled and start is None:
                    start = i
                if not filled and start is not None:
                    blocks.append(start); start = None
            if start is not None:
                blocks.append(start)
            hdr_idx = blocks[-1] if len(blocks) > 1 else None
        top = grid[:hdr_idx] if hdr_idx is not None else grid
        for row in top:
            vals = [c.value for c in row]
            if vals and isinstance(vals[0], str) and len(vals) > 1 and vals[1] is not None:
                sd.summary.setdefault(_key(vals[0]), vals[1])
        if hdr_idx is None:
            return sd
        sd.headers = [str(c.value).strip() if c.value is not None else '' for c in grid[hdr_idx]]
        keys = [_key(h) for h in sd.headers]
        for row in grid[hdr_idx + 1:]:
            vals = [c.value for c in row]
            if not any(v is not None for v in vals):
                continue
            first = row[0]
            if _fill_rgb(first) == _TOTAL_COLOR or str(first.value or '').strip() in ('전체 합계', '합계', '총계'):
                continue
            sd.rows.append({k: v for k, v in zip(keys, vals) if k})
        return sd

    def get(self, name) -> SheetData | None:
        k = _key(name)
        if k in self.sheets:
            return self.sheets[k]
        # 엑셀 시트명은 31자 제한으로 잘릴 수 있으므로 앞부분 일치도 허용
        for sk, sd in self.sheets.items():
            if sk.startswith(k[:31]) or k.startswith(sk):
                return sd
        return None


# ─── 필터 / 계산식 ───────────────────────────────────────────────────────────

def _co_key(s) -> str:
    """회사명 비교용 — 괄호 안(개별·연결·(1))·주식회사·㈜·문장부호·대소문자 무시."""
    s = re.sub(r'\([^)]*\)|주식회사|㈜', '', str(s or ''))
    return re.sub(r'[^0-9A-Za-z가-힣]', '', s).upper()


def is_group_company(name, group_keys) -> bool:
    """이름이 그룹 회사와 같거나 한쪽이 다른 쪽으로 시작하면 (예: PT. EINS TREND GLOBAL ↔ PT.EINS TREND)."""
    k = _co_key(name)
    if len(k) < 4:
        return False
    return any(g and (k == g or (len(g) >= 6 and k.startswith(g)) or (len(k) >= 6 and g.startswith(k)))
               for g in group_keys)


def _match_where(row: dict, where: str, group_keys=()) -> bool:
    for cond in [c.strip() for c in (where or '').split(';') if c.strip()]:
        m = re.match(r'^(.+?)(!@|@|!=|=|~)(.*)$', cond)
        if m and m.group(2) in ('@', '!@'):
            col = _key(m.group(1))
            if col not in row:
                raise KeyError(f'필터 열 없음: {m.group(1)}')
            if not group_keys:
                raise ValueError('그룹 회사 목록이 없음 (company_master)')
            hit = is_group_company(row.get(col), group_keys)
            if hit != (m.group(2) == '@'):
                return False
            continue
        if not m:
            raise ValueError(f'필터 형식 오류: {cond}')
        col, op, vals = _key(m.group(1)), m.group(2), [_key(v) for v in m.group(3).split('|')]
        if col not in row:
            raise KeyError(f'필터 열 없음: {m.group(1)}')
        cell = _key(row.get(col))
        if op == '=' and cell not in vals:
            return False
        if op == '!=' and cell in vals:
            return False
        if op == '~' and not any(v in cell for v in vals):
            return False
    return True


_OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
        ast.Div: operator.truediv, ast.USub: operator.neg, ast.UAdd: operator.pos}


def _safe_eval(expr: str, env: dict) -> float:
    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return n.value
        if isinstance(n, ast.Name):
            return env[n.id]
        if isinstance(n, ast.BinOp) and type(n.op) in _OPS:
            return _OPS[type(n.op)](ev(n.left), ev(n.right))
        if isinstance(n, ast.UnaryOp) and type(n.op) in _OPS:
            return _OPS[type(n.op)](ev(n.operand))
        raise ValueError('허용되지 않는 계산식')
    return ev(ast.parse(expr, mode='eval'))


def evaluate(sheets: NoteSheets, sheet_name: str, expr: str, where: str = '', round_unit=None) -> float:
    """round_unit: 주면 데이터 행마다 그 단위로 반올림한 뒤 더한다 (표의 합계가 행 합계와 맞도록)."""
    sd = sheets.get(sheet_name)
    if sd is None:
        raise KeyError(f'시트 없음: {sheet_name}')
    env, i = {}, [0]

    def var(v):
        i[0] += 1
        name = f'_v{i[0]}'
        env[name] = v
        return name

    def col_sum(m):
        col = _key(m.group(1))
        if sd.rows and col not in sd.rows[0] and not any(col in r for r in sd.rows):
            raise KeyError(f'열 없음: {m.group(1)} (시트 {sd.name})')
        if not sd.rows and col not in [_key(h) for h in sd.headers]:
            raise KeyError(f'열 없음: {m.group(1)} (시트 {sd.name})')
        total = 0.0
        for r in sd.rows:
            if where and not _match_where(r, where, getattr(sheets, 'group_keys', ())):
                continue
            v = r.get(col)
            if isinstance(v, (int, float)):
                if round_unit:
                    v = int(abs(v) / round_unit + 0.5) * (1 if v >= 0 else -1) * round_unit
                total += v
        return var(total)

    def summ(m):
        k = _key(m.group(1))
        if k not in sd.summary:
            raise KeyError(f'요약값 없음: {m.group(1)} (시트 {sd.name})')
        v = sd.summary[k]
        return var(float(v) if isinstance(v, (int, float)) else 0.0)

    py = re.sub(r'\[([^\]]+)\]', col_sum, expr)
    py = re.sub(r'\{([^}]+)\}', summ, py)
    return float(_safe_eval(py, env))


# ─── 매핑 적용 ──────────────────────────────────────────────────────────────

def load_mapping(path=None) -> dict:
    with open(path or MAPPING_FILE, encoding='utf-8') as f:
        return json.load(f)


def _plan_by_name(doc, tbl, t, sheets, default_unit) -> list[dict]:
    """tables[].by_name — 회사별 명세 표를 시트 행과 이름으로 맞춰 채운다 (위 설명 참고)."""
    conf = t['by_name']
    base = {'table_id': t.get('id', ''), 'table_name': t.get('name', ''), 'review': False,
            'sheet': t.get('sheet', '')}
    sd = sheets.get(t.get('sheet', ''))
    if tbl is None or sd is None:
        return [dict(base, row='', col='', old='', new='', raw=None, status='error', expr='',
                     message='DSD 에서 표를 찾지 못함' if tbl is None else f"시트 없음: {t.get('sheet')}")]
    unit = t.get('unit', default_unit) or 1
    where = t.get('where', '')
    gk = getattr(sheets, 'group_keys', ())
    key_col = _key(conf['key'])
    srows = [r for r in sd.rows if not where or _match_where(r, where, gk)]
    cols = {}
    for h, expr in conf['cols'].items():
        ci = tbl.find_col(h)
        if ci is not None:
            cols[h] = (ci, _key(expr.strip('[]')))

    def rnd(v):
        v = v if isinstance(v, (int, float)) else 0.0
        return int(abs(v) / unit + 0.5) * (1 if v >= 0 else -1)

    by_key = {}
    for r in srows:
        by_key.setdefault(_co_key(r.get(key_col)), []).append(r)
    alias = {_co_key(k): _co_key(v) for k, v in (conf.get('aliases') or {}).items()}
    total_key = _key(conf.get('total', '합계'))
    pcts = {}
    for h, (pcol, dec) in (conf.get('pct') or {}).items():
        ci = tbl.find_col(h)
        if ci is not None:
            pcts[h] = (ci, _key(pcol), int(dec))

    def pct_text(hits, pcol, dec):
        v = next((x.get(pcol) for x in hits if isinstance(x.get(pcol), (int, float))), None)
        return None if v is None else f'{v * 100:.{dec}f}%'
    out, used, total_row, last_row = [], set(), None, None

    def item(lab, h, cell, val, expr):
        new = fmt_amount(val, 0)
        it = dict(base, row=lab, col=h, old=cell.text, new=new, raw=val * unit, expr=expr, message='',
                  dsd_table=tbl.index, _cell=cell)
        o, n = parse_amount(it['old']), parse_amount(new)
        it['status'] = 'ok' if (o is not None and n is not None and o == n) else 'changed'
        return it

    for r in tbl.body_rows():
        first = next((c for c in r if c.col == 0), None)
        lab = first.text.strip() if first is not None else ''
        if not lab:
            continue
        if _key(re.sub(r'\(\*\d*\)', '', lab)) == total_key:
            total_row = r
            break
        if not any(tbl.cell_at(r, ci) is not None for ci, _ in cols.values()):
            continue                     # '시장성없는 지분증권' 같은 구분 행
        k = alias.get(_co_key(lab), _co_key(lab))
        hits = by_key.get(k) or []
        if hits:
            used.add(k)
        last_row = r
        for h, (ci, col) in cols.items():
            cell = tbl.cell_at(r, ci)
            if cell is None:
                continue
            val = sum(rnd(x.get(col)) for x in hits)
            out.append(item(lab, h, cell, val, f"{conf['key']}={k or lab} [{col}]" if hits else '시트에 없음 → -'))
        for h, (ci, pcol, dec) in pcts.items():
            cell = tbl.cell_at(r, ci)
            txt = pct_text(hits, pcol, dec) if hits else None
            if cell is None or txt is None:
                continue
            out.append(dict(base, row=lab, col=h, old=cell.text, new=txt, raw=None, expr=f'[{pcol}]',
                            message='', dsd_table=tbl.index, _cell=cell, _text=True,
                            status='ok' if cell.text.strip() == txt else 'changed'))
    # 시트에만 있는 회사 → 합계 행 위에 새 줄
    tpl_row = last_row
    if tpl_row is not None:
        ri = tbl.rows.index(tpl_row)
        a, b = tbl.row_spans[ri]
        raw_tpl = doc.raw_span(a, b)
        tri = tbl.rows.index(total_row) if total_row is not None else ri + 1
        pos = tbl.row_spans[tri][0] if tri < len(tbl.row_spans) else b
        nxt = tbl.row_spans[ri + 1][0] if ri + 1 < len(tbl.row_spans) else b
        sep = doc.text[b:nxt] if nxt > b else '\n'
        for k, hits in by_key.items():
            if k in used:
                continue
            name = re.sub(r'\(\*\d*\)', '', str(hits[0].get(key_col) or '')).strip()
            content = {0: _html.escape(name, quote=False)}
            for h, (ci, col) in cols.items():
                content[ci] = fmt_amount(sum(rnd(x.get(col)) for x in hits), 0)
            for h, (ci, pcol, dec) in pcts.items():
                content[ci] = pct_text(hits, pcol, dec) or '-'
            it_cols = iter([c.col for c in tpl_row])
            new_row = re.sub(r'(<T[DE][^>]*>)(.*?)(</T[DE]>)',
                             lambda m: m.group(1) + content.get(next(it_cols), '-') + m.group(3),
                             raw_tpl, flags=re.S)
            new_row = re.sub(r'ACODE="[^"]*"', 'ACODE=""', new_row)
            vals = ', '.join(f"{h} {content[ci]}" for h, (ci, _c) in cols.items())
            out.append(dict(base, row=name, col='줄 추가', old='', new=vals, raw=None, status='changed',
                            expr=f"{conf['key']}={name} (틀에 없는 회사)", dsd_table=tbl.index,
                            message='틀 DSD 에 없는 회사 — 합계 위에 줄을 추가합니다 (지분율·주석표시는 직접 확인)',
                            _insert=(pos, new_row + sep)))
    # 합계 = 시트 행마다 반올림한 값의 합 (표에 넣은 줄들의 합과 같다)
    if total_row is not None:
        for h, (ci, col) in cols.items():
            cell = tbl.cell_at(total_row, ci)
            if cell is not None:
                out.append(item('합계', h, cell, sum(rnd(x.get(col)) for x in srows), f'시트 합계 [{col}]'))
    return out


def _plan_insert_row(doc, tbl, item, c, t, ci, sheets, default_unit):
    """틀에 없는 행(cells[].insert)을 기준 행 아래에 추가하는 계획을 item 에 채운다. 금액이 0 이면 추가하지 않는다."""
    where = ';'.join(x for x in (t.get('where', ''), c.get('where', '')) if x)
    unit = c.get('unit', t.get('unit', default_unit)) or 1
    item['raw'] = evaluate(sheets, item['sheet'], c['expr'], where, unit if c.get('round_rows') else None)
    item['new'] = fmt_amount(item['raw'] / unit, int(c.get('decimals', t.get('decimals', 0))))
    if not parse_amount(item['new']):
        item.update(status='ok', message='틀에 없는 줄 — 금액이 없어 추가하지 않음')
        return
    base = next((x for x in (tbl.find_row(lab.strip()) for lab in c['insert'].split('|')) if x is not None), None)
    if base is None:
        raise KeyError('행 을(를) 찾지 못함 (추가할 자리도 없음)')
    ri = tbl.rows.index(base)
    a, b = tbl.row_spans[ri]
    near = ri if ri + 1 < len(tbl.row_spans) else ri - 1          # 줄 사이 공백은 이웃 줄에서
    sep = doc.text[tbl.row_spans[near][1]:tbl.row_spans[near + 1][0]]
    label = str(c['row']).split('|')[0].strip()
    content = {0: _html.escape(label, quote=False), ci: item['new']}
    cols = iter([x.col for x in base])
    row = re.sub(r'(<T[DE][^>]*>)(.*?)(</T[DE]>)',
                 lambda m: m.group(1) + content.get(next(cols), '-') + m.group(3), doc.raw_span(a, b), flags=re.S)
    item.update(status='changed', message='틀 DSD 에 없는 줄 — 추가합니다 (전기는 -)',
                _insert=(b, sep + re.sub(r'ACODE="[^"]*"', 'ACODE=""', row)))


def plan(doc: DSDDocument, sheets: NoteSheets, mapping: dict) -> list[dict]:
    """칸별 결과 목록. status: ok(같음) / changed(바뀜) / error."""
    out = []
    default_unit = mapping.get('unit', 1000)
    names = list(mapping.get('_group_companies') or []) + list(mapping.get('group_aliases') or [])
    sheets.group_keys = {_co_key(n) for n in names if _co_key(n)}
    for t in mapping.get('tables', []):
        if t.get('paused'):              # 잠시 끈 표 (예: 주석 22 — 패키지 수정 전까지 빈칸)
            continue
        base = {'table_id': t.get('id', ''), 'table_name': t.get('name', '')}
        tbl = doc.find_table(t['anchor'], int(t.get('nth', 1)), t.get('caption', ''))
        if t.get('by_name'):
            try:
                out += _plan_by_name(doc, tbl, t, sheets, default_unit)
            except Exception as e:  # noqa: BLE001
                out.append(dict(base, row='', col='', old='', new='', raw=None, status='error',
                                review=False, expr='', message=str(e)))
            continue
        planned = {}                     # 칸 → 이 표에서 앞서 계산한 결과 (sum_above 용)
        for c in t.get('cells', []):
            item = dict(base, row=c['row'], col=c['col'], old='', new='', raw=None,
                        status='error', message='', review=bool(c.get('review')),
                        sheet=c.get('sheet') or t.get('sheet', ''), expr=c['expr'])
            out.append(item)
            if tbl is None:
                item['message'] = 'DSD 에서 표를 찾지 못함'
                continue
            item['dsd_table'] = tbl.index
            r = next((x for x in (tbl.find_row(lab.strip(), int(c.get('row_nth', 1)))
                                  for lab in str(c['row']).split('|')) if x is not None), None)
            if r is not None and '|' in str(c['row']):
                item['row'] = next((x.text for x in r if x.col == 0), item['row'])   # 실제로 찾은 행 문구
            ci = tbl.find_col(c['col'])
            if r is None and ci is not None and c.get('insert'):
                try:
                    _plan_insert_row(doc, tbl, item, c, t, ci, sheets, default_unit)
                except Exception as e:  # noqa: BLE001 — 사용자에게 사유 표시
                    item['message'] = str(e)
                continue
            if r is None or ci is None:
                item['message'] = ('행' if r is None else '열') + ' 을(를) 찾지 못함'
                continue
            cell = tbl.cell_at(r, ci)
            if cell is None:
                item['message'] = '병합된 칸이라 쓸 수 없음'
                continue
            item['old'] = cell.text
            if c.get('sum_above'):
                # 표 합계 = 위 행들의 그 열 값 (이번에 채우는 칸은 새 값, 확인필요 칸·나머지는 틀 값)
                total = 0.0
                for rr in tbl.body_rows():
                    if rr is r:
                        break
                    x = tbl.cell_at(rr, ci)
                    if x is None or x is cell:
                        continue
                    p_it = planned.get(id(x))
                    txt = p_it['new'] if (p_it and not p_it.get('review') and p_it['status'] != 'error') else x.text
                    total += parse_amount(txt) or 0.0
                unit = c.get('unit', t.get('unit', default_unit)) or 1
                item['raw'] = total * unit
                item['new'] = fmt_amount(total, int(c.get('decimals', t.get('decimals', 0))))
                item['_cell'] = cell
                o, n = parse_amount(item['old']), parse_amount(item['new'])
                item['status'] = 'ok' if o is not None and n is not None and o == n else 'changed'
                continue
            try:
                where = ';'.join(x for x in (t.get('where', ''), c.get('where', '')) if x)
                unit = c.get('unit', t.get('unit', default_unit)) or 1
                raw = evaluate(sheets, c.get('sheet') or t.get('sheet', ''), c['expr'], where,
                               unit if c.get('round_rows') else None)
            except Exception as e:  # noqa: BLE001 — 사용자에게 사유 표시
                item['message'] = str(e)
                continue
            val = raw / unit
            item['raw'] = raw
            item['new'] = fmt_amount(val, int(c.get('decimals', t.get('decimals', 0))))
            item['_cell'] = cell
            planned[id(cell)] = item
            old_v, new_v = parse_amount(item['old']), parse_amount(item['new'])
            item['status'] = 'ok' if old_v is not None and new_v is not None and old_v == new_v else 'changed'
            lab = next((x for x in r if x.col == 0), None)
            want = str(c['row']).split('|')[0].strip()
            if c.get('rename') and lab is not None and norm(lab.text) != norm(want):
                item['_rename'] = (lab, want)
                item['status'] = 'changed'
                item['message'] = f'줄 이름도 바꿉니다: {lab.text.strip()} → {want}'
    out += plan_sentences(doc, sheets, mapping.get('sentences') or [], bool(mapping.get('_carry')),
                          mapping.get('_fs'))
    if mapping.get('pledged'):
        import dsd_pledge
        out += dsd_pledge.plan_pledged(doc, sheets, mapping['pledged'])
    if mapping.get('tax'):                                                  # 18 법인세비용
        import dsd_tax
        out += dsd_tax.plan_tax(doc, sheets, mapping['tax'], mapping.get('_fs'), bool(mapping.get('_carry')), out)
    return out


def plan_sentences(doc: DSDDocument, sheets: NoteSheets, conf: list, carry: bool = False,
                   fs: dict | None = None) -> list[dict]:
    """sentences[] — 문단 속 숫자를 주석합산 값으로 바꾼다 (위 설명 참고).
    DSD 원문에서 text 를 찾되 글자 사이 공백·줄바꿈·태그는 무시한다.
    숫자 자리: {N}·{N2}… = 당기 (sheet·expr 값), {P}·{P2}… = 전기 — carry(틀이 작년 DSD)면 틀의 같은 번호 {N} 숫자를 옮기고,
    아니면(같은 해 틀) 그대로 둔다.
    당기 값은 sheet·expr 대신 sys(보고용 재무제표 줄 ['BS:줄이름', …] 의 합)로 줄 수 있다. over 가 있으면 그 합으로 나눈 비율."""
    def fs_value(c):
        from dsd_fs import _sys_value
        if not fs:
            raise ValueError('재무제표를 채우지 않아 당기 숫자는 그대로 — 직접 확인')
        try:
            v = sum(_sys_value(fs, x) for x in c['sys'])
            return v / sum(_sys_value(fs, x) for x in c['over']) if c.get('over') else v
        except KeyError as e:
            raise ValueError(str(e.args[0])) from e
        except ZeroDivisionError as e:
            raise ValueError('나눌 금액이 0') from e

    out = []
    gap = r'(?:\s|&nbsp;|<[^>]*>)*'
    lit = lambda x: gap.join(re.escape(ch) for ch in re.sub(r'\s+', '', x))
    slot = re.compile(r'\{[NP]\d?\}')
    for c in conf:
        parts = re.split(r'(\{[NP]\d?\}|\{\$\})', c['text'])
        slots = [x[1:-1] for x in parts if slot.fullmatch(x)]
        of = {k: dict(c, **((c.get('values') or {}).get(k) or {})) for k in slots}
        base = dict(table_id=c.get('id', ''), table_name=c.get('name', ''), col='숫자',
                    old='', new='', raw=None, status='error', message=c.get('message', ''), review=bool(c.get('review')),
                    sheet='보고용 재무제표' if c.get('sys') else c.get('sheet', ''),
                    expr=' + '.join(c['sys']) + (' ÷ ' + ' + '.join(c['over']) if c.get('over') else '')
                    if c.get('sys') else c.get('expr', ''),
                    row=c.get('row') or re.sub(r'\s+', ' ', re.sub(r'\{P\d?\}', '■', re.sub(r'\{N\d?\}', '□', c['text'])).replace('{$}', 'USD')))
        multi = len({k[1:] for k in slots}) > 1
        lab = {k[1:]: of[k].get('label') or f'{k[1:] or 1}번째' for k in slots if k[0] == 'N'}
        items = [dict(base, col=('당기' if k[0] == 'N' else '전기') + (f' {lab[k[1:]]}' if multi else ''))
                 if len(slots) > 1 else dict(base) for k in slots]
        for k, it in zip(slots, items):
            if multi and k[0] == 'N' and not c.get('sys'):
                it['expr'] = of[k].get('expr', '') + (f" ({of[k]['where']})" if of[k].get('where') else '')
            if k[0] == 'P':
                it.update(sheet='', expr='틀의 당기 숫자 (작년 DSD 면)')
        out += items
        pat = ''.join(gap + r'(-?[\d,]+(?:\.\d+)?)' + gap if slot.fullmatch(x)
                      else gap + r'(?:USD|\$)' + gap if x == '{$}' else lit(x) for x in parts)
        m = re.search(pat, doc.text)
        if not m:
            for it in items:
                it['message'] = f"DSD 에서 문장을 찾지 못함: {c['text']}"
            continue
        olds = {k: m.group(n + 1) for n, k in enumerate(slots)}
        for n, (k, it) in enumerate(zip(slots, items)):
            a, b = m.span(n + 1)
            it['old'] = m.group(n + 1)
            if k[0] == 'N':
                v_ = of[k]
                try:
                    raw = fs_value(v_) if v_.get('sys') else evaluate(sheets, v_.get('sheet', ''), v_['expr'],
                                                                      v_.get('where', ''))
                except Exception as e:  # noqa: BLE001
                    it['message'] = str(e)
                    continue
                unit = v_.get('unit', 1) or 1
                v = int(abs(raw) / unit + 0.5) * (1 if raw >= 0 else -1)
                it['raw'] = raw
                it['new'] = f'{v:,}'
            else:
                v = parse_amount(olds['N' + k[1:]] if carry else it['old'])
                v = int(round(v)) if v is not None else None
                it['raw'] = v
                it['new'] = f'{v:,}' if v is not None else it['old']
                if not carry:
                    it['message'] = '틀이 같은 해 DSD — 전기 숫자는 그대로'
            it['status'] = 'ok' if parse_amount(it['old']) == v else 'changed'
            # 단위 오타 바로잡기: 숫자 바로 뒤가 '만원' 인데 금액은 백만원 단위 (25YE 8.3 '전기말: 3,542,070만원')
            if c.get('unit_text') == '백만원' and doc.text[b:b + 2] == '만원':
                b += 2
                it['old'] += '만원'
                it['new'] += '백만원'
                it['status'] = 'changed'
                it['message'] = (it['message'] + ' · ' if it['message'] else '') + "단위 오타 '만원' → '백만원'"
            it['_span'] = (a, b)
        if c.get('fx'):
            out.append(_plan_fx(doc, sheets, c, base, m.end()))
    return out


FX_WORD = {'USD': '달러', 'EUR': '유로', 'JPY': '엔', 'CNY': '위안', 'GBP': '파운드'}


def _plan_fx(doc: DSDDocument, sheets: NoteSheets, c: dict, base: dict, pos: int) -> dict:
    """문장 pos 바로 뒤의 ' 및 USD 962천달러[, EUR 5천유로]' 를 시트의 통화별 합(천 단위)으로 바꾸는 결과 한 건."""
    f = c['fx']
    unit = f.get('unit', 1000) or 1000
    gap = r'(?:\s|&nbsp;|<[^>]*>)*'
    one = gap + r'[A-Z]{3}' + gap + r'[\d,]+' + gap + '천(?:' + '|'.join(FX_WORD.values()) + ')?'
    m = re.compile(gap + '및' + one + '(?:' + gap + ',' + one + ')*').match(doc.text, pos)
    old = re.sub(r'\s+', ' ', re.sub(r'<[^>]*>|&nbsp;', ' ', m.group(0))).strip() if m else ''
    it = dict(base, col='당기 외화', old=old or '(없음)', expr=f"{f.get('expr', '')} ({f.get('where', '')})",
              sheet=c.get('sheet', ''))
    sd = sheets.get(c.get('sheet', ''))
    try:
        if sd is None:
            raise KeyError(f"시트 없음: {c.get('sheet', '')}")
        curs = sorted({str(r.get(_key('통화')) or '').strip().upper() for r in sd.rows
                       if _match_where(r, f.get('where', ''), getattr(sheets, 'group_keys', ()))} - {''},
                      key=lambda x: (x != 'USD', x))
        parts = []
        for cur in curs:
            raw = evaluate(sheets, c['sheet'], f['expr'], f"{f.get('where', '')}; 통화={cur}")
            v = int(abs(raw) / unit + 0.5) * (1 if raw >= 0 else -1)
            if v:
                parts.append(f'{cur} {v:,}천{FX_WORD.get(cur, "")}')
    except Exception as e:  # noqa: BLE001
        it['message'] = str(e)
        return it
    new = ' 및 ' + ', '.join(parts) if parts else ''
    tags = ''.join(re.findall(r'<[^>]*>', m.group(0))) if m else ''      # 문구 사이의 태그(줄바꿈 등)는 남긴다
    it.update(new=new.strip() or '(없음)', status='ok' if new.strip() == old else 'changed',
              _span=(pos, m.end() if m else pos), _raw=new + tags,
              message='외화 보증이 없어 외화 문구를 지웁니다' if old and not parts else
              '틀에 없던 외화 문구를 넣습니다' if parts and not old else '')
    return it


def apply(doc: DSDDocument, results: list[dict], selected=None) -> int:
    """selected: 적용할 결과 순번 집합. None 이면 확인필요(review) 칸을 뺀 전부."""
    n = 0
    spans = {}                                  # 구분 칸 세로 병합 (ROWSPAN 위치 → 바뀐 값) — 줄 추가·삭제를 누적

    def add_rowspan(it):
        if it.get('_rowspan'):
            a, b, delta = it['_rowspan']
            spans[(a, b)] = spans.get((a, b), int(doc.text[a:b])) + delta
            doc.replace_span(a, b, str(spans[(a, b)]))

    for i, it in enumerate(results):
        if selected is None:
            if it.get('review'):
                continue
        elif i not in selected:
            continue
        if it.get('_insert'):                   # 틀에 없는 재무제표 줄 추가
            doc.insert_at(*it['_insert'])
            add_rowspan(it)
            n += 1
            continue
        if it.get('_delete'):                   # 줄 삭제 (그 줄 칸의 편집은 버린다)
            doc.delete_span(*it['_delete'])
            add_rowspan(it)
            n += 1
            continue
        if it.get('_span'):                     # 문장 속 숫자 (sentences), _raw = 표 줄 전체 교체 (pledged)
            if it['status'] == 'changed':
                doc.replace_span(*it['_span'], it.get('_raw', it['new']))
                n += 1
            continue
        cell = it.get('_cell')
        # 값이 같은 칸(ok)은 원문(정렬용 공백 등)을 그대로 둔다
        if cell is not None and it['status'] == 'changed':
            # _text: 표기만 바꾸는 칸(3% → 3.00%)은 숫자가 같아도 글자를 바꾼다
            if (it.get('_text') and cell.text.strip() != it['new']) or                     parse_amount(cell.text) != parse_amount(it['new']):
                doc.set_cell(cell, it['new'])
            if it.get('_rename'):
                lab_cell, new_label = it['_rename']
                doc.set_cell(lab_cell, new_label)
            n += 1
    return n


def public(results: list[dict]) -> list[dict]:
    """JSON 응답용 (내부 셀 객체 제거)."""
    return [{k: v for k, v in it.items() if not k.startswith('_')} for it in results]
