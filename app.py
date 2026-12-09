"""
연결 재무보고 통합 시스템 - Flask 웹 서버
"""

import os
import io
import re
import sys
import time
import uuid
import json
import math
import secrets
import threading
import functools
import traceback
from datetime import datetime
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_file, url_for, session, redirect
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.routing import BaseConverter
from filelock import FileLock

from extractor import extract, validate_local_vs_value_signs, _round_krw
from aggregator import aggregate, write_excel
from company_compare_builder import build_company_compare
from package_verify import (verify_wcf_diff, verify_wcf_accounts,
                            verify_wcf_signs, verify_wcf_code_positive,
                            verify_retirement_benefit,
                            verify_cf3_current_portion_new_borrowing,
                            verify_cf_other_transfer,
                            verify_cf4_other_transfer,
                            verify_cf41_other_transfer,
                            verify_gaap_retained_earnings,
                            verify_wce_label_match,
                            read_other_accounts)
from note_aggregate import (
    extract_l1_borrowings, build_l1_excel,
    extract_l4_loan_facility, build_l4_excel,
    extract_l4_lc, build_l4lc_excel,
    extract_l4_export, build_l4_export_excel,
    extract_l4_guarantees_received, build_l4_guarantees_excel,
    extract_l4_guarantees_provided, build_l4_guarantees_provided_excel,
    extract_l4_lawsuits, build_l4_lawsuits_excel,
    extract_l4_restricted_financial, build_l4_restricted_excel,
    extract_l4_insured_ppe, build_l4_insured_ppe_excel,
    extract_l4_pledged_proceeds, build_l4_pledged_proceeds_excel,
    extract_l4_pledged_assets, build_l4_pledged_assets_excel,
    extract_l4_subsequent_events, build_l4_subsequent_events_excel,
    extract_l4_other_commitments, build_l4_other_commitments_excel,
    extract_l5_noncash, build_l5_noncash_excel,
    extract_l5_ppe_payables, build_l5_ppe_payables_excel,
    extract_l6_provisions, build_l6_provisions_excel, L6_PROV_CATS, L6_PROV_VAR_KEYS, L6_PROV_KEYS,
    _l6_prov_cat,
    extract_a2_securities, build_a2_securities_excel,
    extract_a2_securities_roll, build_a2_securities_roll_excel, A2_ROLL_KEYS,
    extract_a3_ip_roll, build_a3_ip_roll_excel, A3_IP_ROLL_KEYS, A3_IP_ROLL_CATS, A3_IP_ROLL_CODES, A2_ROLL_CODE,
    extract_a3_investment_property_pl, build_a3_investment_pl_excel,
    extract_a3_land_value_investment, build_a3_land_investment_excel,
    extract_a3_land_value_ppe, build_a3_land_ppe_excel,
    extract_a4_construction_balance, build_a4_construction_balance_excel,
    extract_a4_construction_profit, build_a4_construction_profit_excel,
    extract_a4_contract_balance, build_a4_contract_balance_excel,
    extract_a5_rou_changes, build_a5_rou_changes_excel,
    extract_a5_lease_pl, build_a5_lease_pl_excel,
    extract_a6_derivatives, build_a6_derivatives_excel,
    extract_a7_equity_method, build_a7_equity_method_excel,
    extract_f1_ppe, build_f1_ppe_excel, F1_SECTIONS, F1_COLS, F1_VAR_KEYS, f1_net_table, F1_NET_ADJ_KEYS, F1_NET_CATS, F2_SECTIONS, F2_NET_CATS,
    extract_oracle_tb_code, build_f2_goodwill_excel,
    build_all_in_one_excel,
    extract_l2_verification,
    extract_l2_long_term_borrowings, build_l2_long_term_borrowings_excel,
    extract_l2_debentures, build_l2_debentures_excel,
    extract_l2_maturity_analysis, build_l2_maturity_excel, l2_maturity_account_totals,
    L2_MATURITY_FS_ACCOUNTS,
    extract_l3_severance_provision, build_l3_severance_excel,
    extract_l3_pension_funds_movement, build_l3_pension_movement_excel,
    extract_l3_pension_breakdown, build_l3_pension_breakdown_excel,
    extract_l3_pension_managers, build_l3_pension_managers_excel,
    extract_l31_dbo_changes, build_l31_dbo_excel,
    extract_l31_plan_asset_changes, build_l31_plan_asset_excel,
    extract_l31_assumptions, build_l31_assumptions_excel,
    extract_l31_sensitivity, build_l31_sensitivity_excel,
    extract_l31_plan_breakdown, build_l31_plan_breakdown_excel,
    extract_l31_plan_managers, build_l31_plan_managers_excel,
    extract_tx_deferred_tax_changes, build_tx_deferred_tax_changes_excel, tx_deferred_adjust,
    tx_dt_corrections, tx_temp_diff_totals,
    extract_tx_income_tax_breakdown, build_tx_income_tax_breakdown_excel,
    extract_tx_equity_deferred_tax, build_tx_equity_deferred_tax_excel,
    extract_tx_reconciliation, build_tx_reconciliation_excel, tx_reconciliation_adjust,
    extract_tx_unrecognized_temp_diff, build_tx_unrecognized_excel,
    extract_tx_loss_carryforward_maturity, build_tx_loss_maturity_excel,
)
from distribute_token import verify_token as verify_dist_token
import totp_util
from concurrent.futures import ThreadPoolExecutor
from wce_schema import (WCE_TABLES, WCE_EQUITY_GROUPS, WCE_ALL_EQUITY_CODES,
                        get_table as wce_get_table,
                        empty_overrides as wce_empty_overrides,
                        to_local_code as wce_to_local_code,
                        to_local_label as wce_to_local_label)
from consol_schema import (load_template as consol_load_template,
                           list_groups as consol_list_groups,
                           get_group as consol_get_group,
                           upsert_group as consol_upsert_group,
                           delete_group as consol_delete_group,
                           effective_companies as consol_effective_companies,
                           get_journal as consol_get_journal,
                           set_journal as consol_set_journal,
                           set_journal_partial as consol_set_journal_partial,
                           delete_journal as consol_delete_journal,
                           get_prior as consol_get_prior,
                           set_prior as consol_set_prior,
                           prior_year_of, prior_period_of,
                           BS_FIELDS as PRIOR_BS_FIELDS,
                           PL_FIELDS as PRIOR_PL_FIELDS)
from consol_engine import (compute as consol_compute,
                           compute_with_rollup as consol_compute_with_rollup,
                           make_journal_template as consol_make_journal_template,
                           parse_journal_excel as consol_parse_journal_excel,
                           validate_balance as consol_validate_balance,
                           validate_codes_present as consol_validate_codes_present,
                           auto_bridge_pl_bs as consol_auto_bridge,
                           write_consolidation_excel as consol_write_excel)
from cf_engine import (compute_cf as cf_compute,
                       load_mapping as cf_load_mapping,
                       save_mapping_v2 as cf_save_mapping_v2,
                       write_cash_worksheet_excel as cf_write_excel,
                       ETC_NONCASH_CODES as CF_ETC_NONCASH_CODES,
                       CAPITAL_WATCH_CODES as CF_CAPITAL_WATCH_CODES,
                       prior_year_4q as cf_prior_year_4q,
                       compute_fund_adjustments_global_sae as cf_fund_adj_global_sae)
import distribute_builder as dbuilder
from audit_pack import build_audit_pack

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB per file
app.config['TEMPLATES_AUTO_RELOAD'] = True  # 템플릿 파일 수정 시 재시작 없이 반영


class _UidConverter(BaseConverter):
    """업로드 파일 uid 전용 컨버터 — uuid4()[:8] 8자리 hex 만 매칭.

    이렇게 좁혀두면 향후 /files/<신규경로> 류 라우트가 변수 매칭에 빨려들어가
    405(Method Not Allowed)로 떨어지는 사고를 막을 수 있다.
    """
    regex = r'[0-9a-fA-F]{8}'


app.url_map.converters['uid'] = _UidConverter

# 서버 재시작 후에도 세션 유지를 위해 SECRET_KEY를 파일에 저장
_KEY_FILE = Path('secret_key.bin')
if _KEY_FILE.exists():
    app.config['SECRET_KEY'] = _KEY_FILE.read_bytes()
else:
    _key = os.urandom(24)
    _KEY_FILE.write_bytes(_key)
    app.config['SECRET_KEY'] = _key

UPLOAD_DIR = Path('uploads')
RESULTS_DIR = Path('results')
JOURNAL_DIR = UPLOAD_DIR / 'journals'           # 업로드된 분개 원본 파일 보관소
STATE_FILE = UPLOAD_DIR / '_state.json'
AUTH_FILE = Path('auth_config.json')
YEARS_FILE = Path('years_config.json')
WCE_FILE = Path('wce_overrides.json')
FX_RATES_FILE = Path('fx_rates.json')
SMTP_CONFIG_FILE = Path('smtp_config.json')     # 메일 발송 SMTP 설정 (관리자가 채움)
OTP_MANUAL_DIR = Path('otp_manual')             # 계정 안내 메일에 첨부할 OTP 등록 매뉴얼(고정 1개)
ALLOWED_EXT = {'.xlsm', '.xlsx', '.xls'}

UPLOAD_DIR.mkdir(exist_ok=True)
RESULTS_DIR.mkdir(exist_ok=True)
JOURNAL_DIR.mkdir(exist_ok=True)

uploaded_files: list[dict] = []

# ─── 파일 잠금 (멀티프로세스·멀티스레드 동시 쓰기 방지) ────────────────────────
# FileLock  : 프로세스 간 배타 잠금 (.lock 파일 기반, Windows/Linux 공통)
# threading.Lock: 동일 프로세스 내 스레드 간 추가 보호
_state_filelock = FileLock(str(STATE_FILE) + '.lock', timeout=10)
_state_threadlock = threading.Lock()
_auth_filelock = FileLock(str(AUTH_FILE) + '.lock', timeout=10)
_years_filelock = FileLock(str(YEARS_FILE) + '.lock', timeout=10)
_wce_filelock = FileLock(str(WCE_FILE) + '.lock', timeout=10)
_fx_rates_filelock = FileLock(str(FX_RATES_FILE) + '.lock', timeout=10)


# ─── 오류 응답 ────────────────────────────────────────────────────────────────

def _json_error(e, status=500):
    """예외 전체(traceback)는 서버 콘솔에만 기록하고, 클라이언트에는 짧은 메시지만 반환.
    내부 경로·파일명·스택 구조가 응답으로 새어나가 정찰 단서가 되는 것을 막는다."""
    print(f'[ERROR] {traceback.format_exc()}', file=sys.stderr)
    return jsonify({'error': str(e)}), status


# ─── 인증 ─────────────────────────────────────────────────────────────────────

def _load_credentials():
    """auth_config.json에서 사용자 정보 로드. 없으면 기본 계정 생성.

    사용자 레코드 형식: {'password': <hash>, 'is_admin': bool}
    이전 형식(문자열 해시)은 자동 마이그레이션.
    """
    if not AUTH_FILE.exists():
        # 널리 알려진 고정 비번(admin123) 대신 매번 무작위 초기 비번을 생성.
        # 비번은 이 콘솔에 단 한 번만 출력되며 파일에는 해시만 저장됨.
        init_pw = secrets.token_urlsafe(12)
        data = {'users': {'admin': {
            'password': generate_password_hash(init_pw),
            'is_admin': True,
        }}}
        with open(AUTH_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2)
        print('=' * 60)
        print('[인증] 기본 관리자 계정이 생성되었습니다.')
        print(f'[인증]   아이디  : admin')
        print(f'[인증]   초기비번: {init_pw}')
        print('[인증] 이 비밀번호는 지금 한 번만 표시됩니다. 즉시 기록 후')
        print('[인증] 로그인하여 /change-password 에서 변경하세요.')
        print('=' * 60)
        return data['users']

    with open(AUTH_FILE, 'r', encoding='utf-8') as f:
        data = json.load(f)
    users = data.get('users', {})

    # 이전 형식(문자열 해시) → 딕셔너리 마이그레이션
    migrated = False
    for u, v in list(users.items()):
        if isinstance(v, str):
            users[u] = {'password': v, 'is_admin': (u == 'admin'), 'assigned_companies': []}
            migrated = True
        elif isinstance(v, dict) and 'assigned_companies' not in v:
            v['assigned_companies'] = []
            migrated = True
    # 권한그룹(permission_group) 마이그레이션:
    # is_admin=True → 'system_admin', is_admin=False → 'finance_member'
    for u, v in users.items():
        if isinstance(v, dict) and not v.get('permission_group'):
            v['permission_group'] = 'system_admin' if v.get('is_admin') else 'finance_member'
            migrated = True
    if migrated:
        with open(AUTH_FILE, 'w', encoding='utf-8') as f:
            json.dump({'users': users}, f, indent=2)
        print('[인증] 사용자 데이터 형식 업그레이드 완료')
    return users


CREDENTIALS = _load_credentials()


def _save_credentials():
    with _auth_filelock:
        _atomic_write_json(AUTH_FILE, {'users': CREDENTIALS})


def _get_hash(username):
    rec = CREDENTIALS.get(username)
    if isinstance(rec, dict):
        return rec.get('password')
    return rec


def _is_admin(username):
    rec = CREDENTIALS.get(username)
    if isinstance(rec, dict):
        return bool(rec.get('is_admin'))
    return username == 'admin'


# ─── 2단계 인증(TOTP / Google OTP) ──────────────────────────────────────────
# 정책: 전체 강제('all') — 모든 사용자가 최초 로그인 시 OTP 등록 후 이용.
#       'off' 로 바꾸면 자율(설정한 사용자만 2FA 적용).
TWOFA_MODE = 'all'


def _user_rec(username):
    rec = CREDENTIALS.get(username)
    return rec if isinstance(rec, dict) else None


def _twofa_enabled(username):
    """해당 사용자가 2FA를 활성화(시크릿 등록 완료)했는지."""
    rec = _user_rec(username)
    return bool(rec and rec.get('totp_enabled') and rec.get('totp_secret'))


def _twofa_secret(username):
    rec = _user_rec(username)
    return (rec or {}).get('totp_secret')


def _twofa_required(username):
    """이 사용자가 2FA를 반드시 설정해야 하는지(미설정 시 강제 등록 유도)."""
    return TWOFA_MODE == 'all'


@app.before_request
def _enforce_2fa_setup():
    """2FA 강제 등록 대상이 아직 미설정이면 모든 페이지를 설정 화면으로 유도."""
    if not session.get('force_2fa_setup'):
        return
    ep = request.endpoint or ''
    if ep in ('twofa_setup', 'logout', 'static'):
        return
    if request.method in ('GET', 'HEAD'):
        return redirect(url_for('twofa_setup'))
    return jsonify({'error': '2단계 인증(OTP) 설정을 먼저 완료해주세요.'}), 403


@app.context_processor
def _inject_sidebar_perms():
    """모든 템플릿에서 perms/is_admin 자동 사용 가능하게 주입.
    개별 render_template 호출에서 같은 키를 명시 전달하면 그것이 우선됨.
    로그인 안 된 상태(로그인 페이지 등)는 빈 dict 반환.
    """
    uname = session.get('username')
    if not uname:
        return {}
    return {
        'username': uname,
        'is_admin': _is_admin(uname),
        'perms': {
            'users_manage':    _has_permission(uname, 'users.manage'),
            'years_manage':    _has_permission(uname, 'years.manage'),
            'wce_manage':      _has_permission(uname, 'wce.manage'),
            'fx_manage':       _has_permission(uname, 'fx.manage'),
            'consol_compute':  _has_permission(uname, 'consol.compute'),
            'consol_journal':  _has_permission(uname, 'consol.journal'),
            'affiliate_perf':  _has_permission(uname, 'affiliate.performance'),
            'report_fs':       _has_permission(uname, 'report.fs'),
            'report_edit':     _has_permission(uname, 'report.edit'),
            'inter_review':    _has_permission(uname, 'inter.review'),
            'audit_export':    _has_permission(uname, 'audit.export'),
            'mgmt_export':     _has_permission(uname, 'mgmt.export'),
            'files_upload':    _has_permission(uname, 'files.upload'),
            'files_force_upload': _has_permission(uname, 'files.force_upload'),
            'files_delete':    _has_permission(uname, 'files.delete'),
            'files_reanalyze': _has_permission(uname, 'files.reanalyze'),
            'aggregate_run':   _has_permission(uname, 'aggregate.run'),
            'package_verify':  _has_permission(uname, 'package.verify'),
            'package_query':   _has_permission(uname, 'package.query'),
            'note_aggregate':  _has_permission(uname, 'note.aggregate'),
            'dsd_export':      _has_permission(uname, 'dsd.export'),
            'cash_compute':    _has_permission(uname, 'cash.compute'),
            'cash_mapping':    _has_permission(uname, 'cash.mapping'),
            'distribute_run':  _has_permission(uname, 'distribute.run'),
            'distribute_admin':_has_permission(uname, 'distribute.admin'),
            'coa_audit':       _has_permission(uname, 'coa.audit'),
        },
    }


# 연결그룹 회사 목록에는 없지만 담당자 접근권한상 그 그룹에 속하는 회사.
# Swisstex 3사는 Tegra 패키지 안에서 이미 연결되므로 연결그룹 멤버로 넣으면
# 이중 연결된다. 접근권한 판정에만 쓰고 연결 계산에는 쓰지 않는다.
GROUP_ACCESS_EXTRA = {
    '상역': ['UNIQUE, S.A. DE C.V.', 'SWISSTEX DIRECT, LLC',
             'SWISSTEX EL SALVADOR, S.A. DE C.V.'],
}


def _group_companies_recursive(group_id, _seen=None):
    """그룹과 모든 하위 그룹에 속한 회사명 (결산기간과 무관 — 접근권한 판정용)."""
    _seen = _seen if _seen is not None else set()
    if not group_id or group_id in _seen:
        return []
    _seen.add(group_id)
    g = consol_get_group(group_id)
    if not g:
        return []
    out = [c for c in (g.get('companies') or []) if c]
    out.extend(GROUP_ACCESS_EXTRA.get(g.get('name') or '', []))
    for inc in (g.get('included_groups') or []):
        out.extend(_group_companies_recursive(inc, _seen))
    return out


def _assigned_companies(username):
    """담당 회사 목록 반환. 관리자이거나 담당회사·담당그룹 모두 미지정이면 None (무제한).

    담당그룹만 지정한 경우, 그 그룹(하위 그룹 포함)에 속한 회사를 담당회사로 본다.
    그룹별로 회사를 일일이 고르지 않아도 되도록 하기 위함.
    """
    if _is_admin(username):
        return None
    rec = CREDENTIALS.get(username)
    if not isinstance(rec, dict):
        return None
    lst = [c for c in (rec.get('assigned_companies') or []) if c]
    groups = [gid for gid in (rec.get('assigned_groups') or []) if gid]
    if not lst and not groups:      # 둘 다 미지정 = 무제한
        return None
    out, seen = [], set()
    for c in lst + [x for gid in groups for x in _group_companies_recursive(gid)]:
        k = _norm_co(c)
        if k not in seen:
            seen.add(k); out.append(c)
    return out


# 차입금 집계 기준 — 패키지 합산 미리보기와 계열사별 실적이 공유한다
BORROWING_CODES = ['2100201', '2100202', '2100203', '2100204', '2100205',
                   '2100301', '2100391', '2200101', '2200201', '2200291']
CASH_CODE = '1110101'          # 현금및현금등가물


def _norm_co(s):
    """회사명 정규화 — 비알파벳·언더스코어 제거 + casefold."""
    import re as _re
    return _re.sub(r'[\W_]+', '', str(s or '').casefold(), flags=_re.UNICODE)


def _peer_companies_in_groups(allowed_companies):
    """사용자의 담당회사들이 속한 모든 연결그룹의 직속 companies를 합쳐서 반환.
    동일 그룹 내 다른 회사에 접근하려고 할 때 사용.
    """
    if not allowed_companies:
        return set()
    allowed_set = {_norm_co(c) for c in allowed_companies}
    from consol_schema import list_groups as _list_groups
    peers = set()
    for g in _list_groups():
        group_companies = g.get('companies') or []
        group_set = {_norm_co(c) for c in group_companies}
        if allowed_set & group_set:    # 본인 담당 회사가 이 그룹에 있으면
            peers |= group_set         # 같은 그룹의 모든 직속 회사를 동료로 추가
    return peers


def _can_access_company(username, company_name):
    """해당 사용자가 company_name 에 접근 가능한지 확인.
    직접 담당이거나, 본인 담당회사가 속한 연결그룹의 동료 회사이면 허용.
    """
    allowed = _assigned_companies(username)
    if allowed is None:
        return True
    target = _norm_co(company_name)
    if any(_norm_co(c) == target for c in allowed):
        return True
    # 같은 연결그룹의 다른 회사도 허용 (연결담당자가 그룹 전체 패키지를 관리할 수 있도록)
    return target in _peer_companies_in_groups(allowed)


PERMISSION_GROUPS_FILE = Path('permission_groups.json')
_PG_CACHE = None

def _load_permission_groups(force=False):
    """권한그룹 정의를 디스크에서 로드. 단순 캐시."""
    global _PG_CACHE
    if _PG_CACHE is not None and not force:
        return _PG_CACHE
    if not PERMISSION_GROUPS_FILE.exists():
        _PG_CACHE = {'definitions': [], 'groups': {}}
        return _PG_CACHE
    try:
        with open(PERMISSION_GROUPS_FILE, 'r', encoding='utf-8') as f:
            _PG_CACHE = json.load(f) or {'definitions': [], 'groups': {}}
    except (json.JSONDecodeError, OSError):
        _PG_CACHE = {'definitions': [], 'groups': {}}
    return _PG_CACHE


def _save_permission_groups(data):
    """권한그룹 정의를 디스크에 저장 + 캐시 갱신."""
    global _PG_CACHE
    # _atomic_write_json 이 이미 ensure_ascii=False, indent=2 를 적용함 — 중복 전달 금지
    _atomic_write_json(PERMISSION_GROUPS_FILE, data)
    _PG_CACHE = data


def _ensure_permission_catalog():
    """코드가 새로 도입한 권한 키가 permission_groups.json 에 없으면 보강한다.
    permission_groups.json 은 gitignore 대상이라 배포로 갱신되지 않으므로,
    새 권한은 여기서 시작 시 자가 등록해야 운영 서버 UI에도 나타난다.

    · 정의(definitions)에 없으면 지정 위치에 추가.
    · 그룹 perms 에 키가 '아예 없을 때만' 기본값을 넣는다(관리자가 나중에
      끈 것을 매 재시작마다 되살리지 않도록 idempotent).
    """
    # (key, label, after_key, default_on_groups, category)
    NEW_PERMS = [
        ('files.force_upload', '토큰 검증 우회 업로드(강제)', 'files.upload',
         {'system_admin', 'finance_lead'}, None),
        # 계열사별 실적: 자회사담당자만 제외하고 전 그룹 조회 허용
        ('affiliate.performance', '계열사별 실적 조회', 'consol.compute',
         {'system_admin', 'finance_lead', 'finance_member', 'viewer'}, '연결정산'),
        # 보고용 재무제표: 자회사담당자만 제외하고 전 그룹 조회 허용
        # 보고용 재무제표 — 검증 중이라 우선 시스템관리자만.
        # 공개할 때는 권한그룹 관리에서 해당 그룹을 켜면 된다(코드 수정 불필요).
        ('report.fs', '보고용 재무제표 조회', 'affiliate.performance',
         {'system_admin'}, '연결정산'),
        ('report.edit', '보고용 재무제표 계정추가·수기조정', 'report.fs',
         {'system_admin'}, '연결정산'),
        # 내부거래 검토 — 관리자·연결담당자만
        ('inter.review', '내부거래 검토 (분개 적정성)', 'consol.journal',
         {'system_admin', 'finance_lead'}, '연결정산'),
        # 마감 전 분기의 대시보드·시계열·보고용 재무제표·주요 경영보고 숫자 조회
        ('report.unclosed', '마감 전 결산수치 조회 (잠정치)', 'consol.journal',
         {'system_admin', 'finance_lead'}, '연결정산'),
        # 감사인 제출자료 — 연결정산표·현금정산표·주석합산을 한 파일로 (홈 화면)
        ('audit.export', '감사인 제출자료 추출', 'report.edit',
         {'system_admin', 'finance_lead', 'viewer'}, '연결정산'),
        # 경영진 보고자료 — PPT 인쇄본 형태의 PDF (홈 화면)
        ('mgmt.export', '경영진 보고자료 추출', 'audit.export',
         {'system_admin', 'finance_lead', 'viewer'}, '연결정산'),
        # 패키지 조회 — 업로드 패키지 추출값 조회(계정별 증감 등). 패키지 검증과 같은 그룹에 기본 허용
        ('package.query', '패키지 조회', 'package.verify',
         {'system_admin', 'finance_lead', 'finance_member', 'viewer'}, 'WCE/검증'),
        # DART 감사보고서(DSD) 작성 — 주석합산을 돌리므로 note.aggregate 도 함께 있어야 한다
        ('dsd.export', 'DART 감사보고서(DSD) 작성', 'note.aggregate',
         {'system_admin', 'finance_lead'}, 'WCE/검증'),
    ]
    data = _load_permission_groups(force=True)
    defs = data.get('definitions') or []
    groups = data.get('groups') or {}
    def_keys = [d.get('key') for d in defs]
    changed = False
    for key, label, after_key, default_on, category in NEW_PERMS:
        if key not in def_keys:
            newdef = {'key': key, 'label': label}
            if category:
                newdef['category'] = category
            if after_key in def_keys:
                defs.insert(def_keys.index(after_key) + 1, newdef)
            else:
                defs.append(newdef)
            def_keys = [d.get('key') for d in defs]
            changed = True
        for gid, g in groups.items():
            perms = g.setdefault('perms', {})
            if key not in perms:            # 처음 도입 시에만 기본값 설정
                perms[key] = (gid in default_on)
                changed = True
    if changed:
        data['definitions'] = defs
        data['groups'] = groups
        _save_permission_groups(data)
    # 호출은 _atomic_write_json 정의 이후로 미룬다(_save_permission_groups 가 사용).


def _user_permission_group_id(username):
    """사용자의 권한그룹 ID 반환.
    명시되어 있지 않으면 legacy `is_admin` 플래그를 보고 마이그레이션 기본값을 돌려줌."""
    rec = CREDENTIALS.get(username)
    if not isinstance(rec, dict):
        return 'finance_member'
    gid = rec.get('permission_group')
    if gid:
        return gid
    return 'system_admin' if rec.get('is_admin') else 'finance_member'


def _has_permission(username, key):
    """사용자가 주어진 권한 키를 보유했는지 확인."""
    if not username:
        return False
    rec = CREDENTIALS.get(username)
    if not isinstance(rec, dict):
        return False
    # legacy: is_admin=True 는 전체 권한 (시스템관리자 그룹과 동등)
    if rec.get('is_admin'):
        return True
    gid = _user_permission_group_id(username)
    pg = (_load_permission_groups().get('groups') or {}).get(gid) or {}
    return bool((pg.get('perms') or {}).get(key))


def require_permission(key):
    """특정 권한이 필요한 라우트용 데코레이터."""
    def deco(f):
        @functools.wraps(f)
        def decorated(*args, **kwargs):
            if not session.get('logged_in'):
                if request.method in ('GET', 'HEAD'):
                    return redirect(url_for('login'))
                return jsonify({'error': '로그인이 필요합니다.'}), 401
            if not _has_permission(session.get('username'), key):
                msg = f'권한이 부족합니다. (필요 권한: {key})'
                if request.method in ('GET', 'HEAD'):
                    return msg, 403
                return jsonify({'error': msg}), 403
            return f(*args, **kwargs)
        return decorated
    return deco


def _assigned_groups(username):
    """담당 연결그룹 ID 목록. 관리자/미설정이면 빈 리스트(그룹기준 제한 없음)."""
    if _is_admin(username):
        return []
    rec = CREDENTIALS.get(username)
    if not isinstance(rec, dict):
        return []
    return list(rec.get('assigned_groups') or [])


def _can_access_group(username, group_id):
    """연결정산표 조회·실행(및 대시보드·현금정산표 조회·시계열 등) 접근.
    실행/조회는 기능 권한(라우트의 @require_permission)으로만 통제하고, 그룹 단위로는
    제한하지 않는다 — 어느 연결그룹이든 조회·실행 가능.
    쓰기(분개 업로드/삭제)는 _can_manage_group_journal 로 담당 그룹 기준 별도 제한.
    """
    return True


def _can_manage_group_journal(username, group_id):
    """분개 업로드/삭제 권한 — 담당 연결그룹 또는 담당 회사 기준 제한.
    - 시스템관리자: 항상 허용
    - 담당회사·담당그룹 모두 미지정: 허용(무제한)
    - 담당 연결그룹에 지정된 그룹: 허용
    - 담당회사가 그룹 직속 companies 중 하나라도 포함: 허용
    """
    if _is_admin(username):
        return True
    rec = CREDENTIALS.get(username)
    companies = (rec.get('assigned_companies') if isinstance(rec, dict) else None) or []
    groups    = (rec.get('assigned_groups')    if isinstance(rec, dict) else None) or []
    # 둘 다 미지정 = 무제한
    if not companies and not groups:
        return True
    # 담당 그룹 직접 지정
    if group_id in groups:
        return True
    # 회사 기반 (그룹 직속 companies 교집합)
    if companies:
        from consol_schema import get_group as _get_group
        group_companies = (_get_group(group_id) or {}).get('companies') or []
        allowed_set = {_norm_co(c) for c in companies}
        if any(_norm_co(c) in allowed_set for c in group_companies):
            return True
    return False


def login_required(f):
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('logged_in'):
            if request.method in ('GET', 'HEAD'):
                return redirect(url_for('login'))
            return jsonify({'error': '로그인이 필요합니다.'}), 401
        return f(*args, **kwargs)
    return decorated


def admin_required(f):
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('logged_in'):
            return redirect(url_for('login'))
        if not _is_admin(session.get('username')):
            if request.method in ('GET', 'HEAD'):
                return '관리자 권한이 필요합니다.', 403
            return jsonify({'error': '관리자 권한이 필요합니다.'}), 403
        return f(*args, **kwargs)
    return decorated


# ─── 로그인 무차별 대입 방어 (간이 rate limit) ─────────────────────────────────
# 동일 계정에 대한 비밀번호 추측을 제한. 내부망·단일 프로세스 기준 in-memory.
_LOGIN_MAX_FAILS = 5      # 집계 창 안에서 허용하는 실패 횟수
_LOGIN_WINDOW = 300       # 실패 횟수 집계 창 (초)
_LOGIN_LOCKOUT = 300      # 초과 시 잠금 시간 (초)
_login_fails: dict[str, list] = {}     # username -> [실패 timestamp, ...]
_login_fails_lock = threading.Lock()


def _login_locked_remaining(username):
    """현재 잠금 상태면 해제까지 남은 초(>=1), 아니면 0."""
    now = time.time()
    with _login_fails_lock:
        fails = [t for t in (_login_fails.get(username) or []) if now - t < _LOGIN_WINDOW]
        _login_fails[username] = fails
        if len(fails) >= _LOGIN_MAX_FAILS:
            return max(int(_LOGIN_LOCKOUT - (now - fails[-1])), 1)
        return 0


def _login_record_fail(username):
    now = time.time()
    with _login_fails_lock:
        fails = [t for t in (_login_fails.get(username) or []) if now - t < _LOGIN_WINDOW]
        fails.append(now)
        _login_fails[username] = fails


def _login_clear_fails(username):
    with _login_fails_lock:
        _login_fails.pop(username, None)


@app.route('/login', methods=['GET', 'POST'])
def login():
    if session.get('logged_in'):
        return redirect(url_for('index'))
    error = None
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '')
        locked = _login_locked_remaining(username)
        if locked:
            error = f'로그인 시도가 너무 많습니다. 약 {locked}초 후 다시 시도하세요.'
            return render_template('login.html', error=error)
        hashed = _get_hash(username)
        if hashed and check_password_hash(hashed, password):
            _login_clear_fails(username)
            if _twofa_enabled(username):
                # 비밀번호 통과 → 2단계 인증 대기(로그인 미완료)
                session.clear()
                session['pre_2fa_user'] = username
                session['pre_2fa_at'] = time.time()
                return redirect(url_for('login_2fa'))
            # 2FA 미설정 사용자
            session['logged_in'] = True
            session['username'] = username
            if _twofa_required(username):
                # 전체 강제 모드 → 등록 화면으로 유도(등록 완료 전까지 다른 페이지 차단)
                session['force_2fa_setup'] = True
                return redirect(url_for('twofa_setup'))
            return redirect(url_for('index'))
        _login_record_fail(username)
        error = '아이디 또는 비밀번호가 올바르지 않습니다.'
    return render_template('login.html', error=error)


@app.route('/login/2fa', methods=['GET', 'POST'])
def login_2fa():
    """로그인 2단계: OTP 6자리 검증. pre_2fa_user 세션이 있어야 접근 가능."""
    username = session.get('pre_2fa_user')
    if not username:
        return redirect(url_for('login'))
    # 5분 경과 시 만료
    if time.time() - float(session.get('pre_2fa_at') or 0) > 300:
        session.clear()
        return redirect(url_for('login'))
    error = None
    if request.method == 'POST':
        code = request.form.get('otp', '')
        if totp_util.verify(_twofa_secret(username), code):
            session.clear()
            session['logged_in'] = True
            session['username'] = username
            return redirect(url_for('index'))
        attempts = int(session.get('2fa_attempts') or 0) + 1
        session['2fa_attempts'] = attempts
        if attempts >= 5:
            session.clear()
            return redirect(url_for('login'))
        error = f'인증 코드가 올바르지 않습니다. (남은 시도 {5 - attempts}회)'
    return render_template('login_2fa.html', error=error, username=username)


@app.route('/2fa/setup', methods=['GET', 'POST'])
@login_required
def twofa_setup():
    """OTP 등록(인증 앱에 QR 스캔 후 코드 1회 확인). 강제 등록 대상도 여기로 유도됨."""
    username = session.get('username')
    error = None
    if _twofa_enabled(username):
        # 이미 등록됨 — 재설정은 관리자 초기화 후 가능
        return render_template('twofa_setup.html', already=True, force=False)

    if request.method == 'POST':
        secret = session.get('pending_2fa_secret')
        code = request.form.get('otp', '')
        if not secret:
            error = '세션이 만료되었습니다. 페이지를 새로고침해 다시 시도해주세요.'
        elif totp_util.verify(secret, code):
            rec = _user_rec(username)
            if rec is not None:
                rec['totp_secret'] = secret
                rec['totp_enabled'] = True
                _save_credentials()
            session.pop('pending_2fa_secret', None)
            session.pop('force_2fa_setup', None)
            return redirect(url_for('index'))
        else:
            error = '인증 코드가 올바르지 않습니다. 앱에 표시된 최신 6자리로 다시 입력하세요.'

    # GET 또는 검증 실패 후 재표시 — 동일 시크릿 유지
    secret = session.get('pending_2fa_secret')
    if not secret:
        secret = totp_util.generate_secret()
        session['pending_2fa_secret'] = secret
    uri = totp_util.provisioning_uri(secret, username)
    return render_template('twofa_setup.html', already=False,
                           force=bool(session.get('force_2fa_setup')),
                           secret=secret, otpauth_uri=uri, error=error)


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


@app.route('/change-password', methods=['GET', 'POST'])
@login_required
def change_password():
    msg = None
    error = None
    if request.method == 'POST':
        current = request.form.get('current_password', '')
        new_pw = request.form.get('new_password', '')
        confirm = request.form.get('confirm_password', '')
        username = session.get('username')
        hashed = _get_hash(username)
        if not hashed or not check_password_hash(hashed, current):
            error = '현재 비밀번호가 올바르지 않습니다.'
        elif len(new_pw) < 6:
            error = '새 비밀번호는 6자 이상이어야 합니다.'
        elif new_pw != confirm:
            error = '새 비밀번호가 일치하지 않습니다.'
        else:
            CREDENTIALS[username]['password'] = generate_password_hash(new_pw)
            _save_credentials()
            msg = '비밀번호가 변경되었습니다.'
    return render_template('change_password.html', msg=msg, error=error)


# ─── 계정 안내 메일 (SMTP) ──────────────────────────────────────────────────
def _load_smtp_config():
    """smtp_config.json + 환경변수에서 SMTP 설정 로드. host 비어있으면 미설정."""
    cfg = {'host': '', 'port': 587, 'use_tls': True, 'use_ssl': False,
           'username': '', 'password': '', 'from_addr': '',
           'from_name': '연결 재무보고 시스템', 'login_url': ''}
    if SMTP_CONFIG_FILE.exists():
        try:
            with open(SMTP_CONFIG_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f) or {}
            for k in cfg:
                if k in data and data[k] not in (None, ''):
                    cfg[k] = data[k]
        except Exception:
            pass
    import os as _os
    for k, ev in [('host', 'SMTP_HOST'), ('port', 'SMTP_PORT'), ('username', 'SMTP_USER'),
                  ('password', 'SMTP_PASSWORD'), ('from_addr', 'SMTP_FROM'), ('login_url', 'APP_LOGIN_URL')]:
        v = _os.environ.get(ev)
        if v:
            cfg[k] = int(v) if k == 'port' else v
    return cfg


def _smtp_ready():
    return bool(_load_smtp_config().get('host'))


def _otp_manual_file():
    """등록된 OTP 매뉴얼 파일(첫 파일). 없으면 None."""
    if not OTP_MANUAL_DIR.exists():
        return None
    files = [p for p in sorted(OTP_MANUAL_DIR.iterdir()) if p.is_file()]
    return files[0] if files else None


def _smtp_send(cfg, msg):
    """cfg 설정으로 SMTP 연결해 msg 발송. 예외는 호출측에서 처리."""
    import smtplib, ssl
    port = int(cfg.get('port') or (465 if cfg.get('use_ssl') else 587))
    if cfg.get('use_ssl'):
        with smtplib.SMTP_SSL(cfg['host'], port, context=ssl.create_default_context(), timeout=20) as s:
            if cfg.get('username'):
                s.login(cfg['username'], cfg.get('password', ''))
            s.send_message(msg)
    else:
        with smtplib.SMTP(cfg['host'], port, timeout=20) as s:
            if cfg.get('use_tls'):
                s.starttls(context=ssl.create_default_context())
            if cfg.get('username'):
                s.login(cfg['username'], cfg.get('password', ''))
            s.send_message(msg)


# 연결 시스템 접속 주소 — smtp_config.json 에 login_url 이 없을 때 쓰는 기본값
SYSTEM_LOGIN_URL = 'https://consol.sae-a.com/'


def _send_credentials_email(to_addr, username, password):
    """계정 정보(아이디·비번) + OTP 매뉴얼 첨부 메일 발송. (ok, 메시지) 반환."""
    cfg = _load_smtp_config()
    if not cfg.get('host'):
        return False, 'SMTP 미설정 (smtp_config.json 을 채워주세요)'
    if not to_addr:
        return False, '이메일 주소 없음'
    import mimetypes
    from email.message import EmailMessage
    try:
        msg = EmailMessage()
        from_addr = cfg.get('from_addr') or cfg.get('username') or ''
        msg['From'] = (f"{cfg['from_name']} <{from_addr}>" if cfg.get('from_name') else from_addr)
        msg['To'] = to_addr
        msg['Subject'] = ('[연결 재무보고 통합 시스템] 계정 정보 안내 / '
                          'Your Account Information')
        # smtp_config.json 은 서버별 파일이라 값이 비어 있을 수 있어 기본 주소를 둔다
        login_url = cfg.get('login_url') or SYSTEM_LOGIN_URL
        line = "──────────────────────────────────────\n"
        # 해외 법인 담당자도 받으므로 국문 아래에 영문본을 함께 싣는다
        body = (
            "안녕하세요. 글로벌세아 연결 담당자입니다.\n\n"
            "귀하의 연결 재무보고 통합 시스템 계정이 생성되었습니다.\n\n"
            "[ 계정 정보 ]\n"
            f"· 아이디: {username}\n"
            f"· 임시 비밀번호: {password}\n"
            f"· 접속 주소: {login_url}\n"
            "\n"
            + line +
            "[ 최초 로그인 안내 ]\n"
            "· 위 비밀번호는 최초 접속용 임시 비밀번호입니다.\n"
            "  로그인하신 후 상단 메뉴 [비밀번호 변경]에서 본인만 아는\n"
            "  비밀번호로 변경해 주시기 바랍니다.\n"
            "· 2단계 인증(OTP) 등록 방법은 첨부된 매뉴얼을 참고해 주세요.\n"
            + line + "\n"
            "이용 중 궁금하신 점이 있으시면 본 메일로 회신해 주시기 바랍니다.\n\n"
            "감사합니다.\n"
            "\n\n"
            "══════════════════════════════════════\n"
            "[ English ]\n"
            "══════════════════════════════════════\n\n"
            "Hello,\n\n"
            "This is the Global Sae-A consolidation team.\n"
            "Your account for the Consolidated Financial Reporting System "
            "has been created.\n\n"
            "[ Account Information ]\n"
            f"- User ID: {username}\n"
            f"- Temporary password: {password}\n"
            f"- System URL: {login_url}\n"
            "\n"
            + line +
            "[ First Login ]\n"
            "- The password above is temporary and for your first login only.\n"
            "  After signing in, please change it to a password only you know\n"
            "  from [Change Password] in the top menu.\n"
            "- For two-factor authentication (OTP) setup, please refer to the\n"
            "  attached manual.\n"
            + line + "\n"
            "If you have any questions, please reply to this email.\n\n"
            "Thank you.\n"
        )
        msg.set_content(body)
        manual = _otp_manual_file()
        if manual:
            ctype, _ = mimetypes.guess_type(manual.name)
            maintype, subtype = (ctype.split('/', 1) if ctype else ('application', 'octet-stream'))
            msg.add_attachment(manual.read_bytes(), maintype=maintype, subtype=subtype, filename=manual.name)

        _smtp_send(cfg, msg)
        return True, f'{to_addr} 로 발송 완료'
    except Exception as e:
        return False, f'발송 실패: {type(e).__name__}: {e}'


@app.route('/admin/smtp-test', methods=['POST'])
@require_permission('users.manage')
def admin_smtp_test():
    """현재 SMTP 설정으로 지정 주소에 테스트 메일 1통 발송 (설정 확인용)."""
    data = request.get_json(silent=True) or {}
    to_addr = (data.get('email') or '').strip()
    if not to_addr:
        return jsonify({'ok': False, 'error': '받는 이메일 주소를 입력하세요.'}), 400
    cfg = _load_smtp_config()
    if not cfg.get('host'):
        return jsonify({'ok': False, 'error': 'SMTP 미설정 — smtp_config.json 을 먼저 채워주세요.'}), 400
    from email.message import EmailMessage
    try:
        msg = EmailMessage()
        from_addr = cfg.get('from_addr') or cfg.get('username') or ''
        msg['From'] = (f"{cfg['from_name']} <{from_addr}>" if cfg.get('from_name') else from_addr)
        msg['To'] = to_addr
        msg['Subject'] = '[연결 재무보고 통합 시스템] SMTP 테스트 메일'
        msg.set_content('이 메일이 보이면 SMTP 설정이 정상입니다.\n'
                        '계정 안내 메일도 이 설정으로 발송됩니다.')
        _smtp_send(cfg, msg)
        return jsonify({'ok': True, 'msg': f'{to_addr} 로 테스트 메일을 보냈습니다. 받은편지함을 확인하세요.'})
    except Exception as e:
        return jsonify({'ok': False, 'error': f'{type(e).__name__}: {e}'}), 500


@app.route('/admin/otp-manual', methods=['POST'])
@require_permission('users.manage')
def admin_upload_otp_manual():
    """계정 안내 메일에 첨부할 OTP 등록 매뉴얼(고정 1개) 업로드/교체."""
    f = request.files.get('file')
    if not f or not f.filename:
        return redirect(url_for('admin_users', error='매뉴얼 파일이 없습니다.'))
    OTP_MANUAL_DIR.mkdir(exist_ok=True)
    # 기존 매뉴얼 1개만 유지 → 모두 제거 후 새로 저장
    for p in OTP_MANUAL_DIR.iterdir():
        if p.is_file():
            try:
                p.unlink()
            except Exception:
                pass
    safe = os.path.basename(f.filename.replace('\\', '/'))
    f.save(str(OTP_MANUAL_DIR / safe))
    return redirect(url_for('admin_users', msg=f'OTP 매뉴얼 등록 완료: {safe}'))


@app.route('/admin/smtp-config', methods=['POST'])
@require_permission('users.manage')
def admin_save_smtp_config():
    """웹 화면에서 입력한 SMTP 설정을 서버의 smtp_config.json 에 저장.
    비밀번호 칸이 비어 있으면 기존 비밀번호를 유지한다.
    """
    cur = _load_smtp_config()

    def _b(v):
        return str(v).lower() in ('1', 'true', 'on', 'yes')

    try:
        port = int((request.form.get('port') or '587').strip())
    except ValueError:
        port = 587

    pw = request.form.get('password') or ''
    new = {
        'host':      (request.form.get('host') or '').strip(),
        'port':      port,
        'use_tls':   _b(request.form.get('use_tls')),
        'use_ssl':   _b(request.form.get('use_ssl')),
        'username':  (request.form.get('username') or '').strip(),
        'password':  pw if pw else cur.get('password', ''),   # 빈칸이면 기존 유지
        'from_addr': (request.form.get('from_addr') or '').strip(),
        'from_name': (request.form.get('from_name') or '연결 재무보고 통합 시스템').strip(),
        'login_url': (request.form.get('login_url') or '').strip(),
    }
    try:
        with open(SMTP_CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(new, f, ensure_ascii=False, indent=2)
        return redirect(url_for('admin_users', msg='메일(SMTP) 설정을 저장했습니다. 테스트 메일로 확인해 보세요.'))
    except Exception as e:
        return redirect(url_for('admin_users', error=f'SMTP 설정 저장 실패: {e}'))


# ─── 관리자 전용 사용자 관리 ────────────────────────────────────────────────

@app.route('/admin/users', methods=['GET'])
@require_permission('users.manage')
def admin_users():
    pg_data = _load_permission_groups()
    pg_groups = pg_data.get('groups') or {}
    # 연결그룹(담당 그룹 지정용) id→name 맵
    consol_groups = [{'id': g.get('id'), 'name': g.get('name', g.get('id'))}
                     for g in consol_list_groups()]
    cg_name = {g['id']: g['name'] for g in consol_groups}
    users_view = []
    for u in sorted(CREDENTIALS.keys()):
        gid = _user_permission_group_id(u)
        rec = CREDENTIALS[u] if isinstance(CREDENTIALS[u], dict) else {}
        agroups = rec.get('assigned_groups', []) or []
        users_view.append({
            'username': u,
            'name': rec.get('name', ''),
            'email': rec.get('email', ''),
            'is_admin': _is_admin(u),
            'is_self': u == session.get('username'),
            'permission_group': gid,
            'permission_group_name': (pg_groups.get(gid) or {}).get('name', gid),
            'assigned_companies': rec.get('assigned_companies', []),
            'assigned_groups': agroups,
            'assigned_group_names': [cg_name.get(x, x) for x in agroups],
            'twofa_enabled': _twofa_enabled(u),
        })
    # 권한그룹 드롭다운 옵션
    group_options = [
        {'id': gid, 'name': g.get('name', gid)}
        for gid, g in pg_groups.items()
    ]
    _otp_m = _otp_manual_file()
    _scfg = _load_smtp_config()
    smtp_cfg_view = {k: _scfg.get(k) for k in
                     ('host', 'port', 'use_tls', 'use_ssl', 'username', 'from_addr', 'from_name', 'login_url')}
    return render_template('admin_users.html', users=users_view,
                           permission_groups=group_options,
                           consol_groups=consol_groups,
                           smtp_ready=_smtp_ready(),
                           smtp_cfg=smtp_cfg_view,
                           smtp_has_password=bool(_scfg.get('password')),
                           otp_manual_name=(_otp_m.name if _otp_m else None),
                           msg=request.args.get('msg'),
                           error=request.args.get('error'))


@app.route('/admin/users/create', methods=['POST'])
@require_permission('users.manage')
def admin_create_user():
    username = request.form.get('username', '').strip()
    password = request.form.get('password', '')
    email = (request.form.get('email') or '').strip()
    name = (request.form.get('name') or '').strip()[:50]
    # 신규: 권한그룹 선택 (없으면 finance_member 기본)
    pg_id = (request.form.get('permission_group_create') or '').strip()

    # 생성 화면에서 바로 지정한 담당회사·담당그룹 (선택). 생성 후 다시 찾아
    # 지정하지 않아도 되도록 한 번에 받는다.
    def _json_list(field):
        try:
            v = json.loads(request.form.get(field) or '[]')
            return [str(x).strip() for x in v if str(x).strip()] if isinstance(v, list) else []
        except (json.JSONDecodeError, TypeError):
            return []

    companies = _json_list('assigned_companies')
    valid_gids = {g.get('id') for g in consol_list_groups()}
    groups = [g for g in _json_list('assigned_groups') if g in valid_gids]

    if not re.fullmatch(r'[A-Za-z0-9_\-\.]{3,30}', username):
        return redirect(url_for('admin_users', error='아이디는 3~30자의 영문/숫자/_-. 만 사용 가능합니다.'))
    if len(password) < 6:
        return redirect(url_for('admin_users', error='비밀번호는 6자 이상이어야 합니다.'))
    if username in CREDENTIALS:
        return redirect(url_for('admin_users', error=f'이미 존재하는 아이디입니다: {username}'))

    pg_groups = (_load_permission_groups().get('groups') or {})
    if pg_id not in pg_groups:
        pg_id = 'finance_member'

    # 권한 상승 차단: 시스템관리자 그룹으로의 계정 생성은 관리자(is_admin)만 가능.
    if pg_id == 'system_admin' and not _is_admin(session.get('username')):
        return redirect(url_for('admin_users', error='시스템관리자 계정 생성은 시스템관리자만 할 수 있습니다.'))

    is_admin_acct = (pg_id == 'system_admin')
    CREDENTIALS[username] = {
        'password': generate_password_hash(password),
        'is_admin': is_admin_acct,
        'permission_group': pg_id,
        # 관리자 계정은 전 회사·전 그룹 접근이라 담당 지정이 의미 없다
        'assigned_companies': [] if is_admin_acct else companies,
        'assigned_groups': [] if is_admin_acct else groups,
        'email': email,
        'name': name,
    }
    _save_credentials()
    pg_name = (pg_groups.get(pg_id) or {}).get('name', pg_id)
    scope = ''
    if not is_admin_acct and (companies or groups):
        parts = []
        if companies:
            parts.append(f'담당회사 {len(companies)}개사')
        if groups:
            gmap = {g['id']: g.get('name', g['id']) for g in consol_list_groups()}
            parts.append('담당그룹 ' + ', '.join(gmap.get(g, g) for g in groups))
        scope = ' · ' + ' / '.join(parts)

    # 이메일 입력 시 계정정보(아이디·비번) + OTP 매뉴얼 자동 발송
    mail_note = ''
    if email:
        ok, m = _send_credentials_email(email, username, password)
        mail_note = f' · 메일 {"✅" if ok else "⚠"} {m}'
    return redirect(url_for('admin_users',
                            msg=f'계정 생성 완료: {username} (권한그룹: {pg_name}){scope}{mail_note}'))


@app.route('/admin/users/<username>/name', methods=['POST'])
@require_permission('users.manage')
def admin_set_user_name(username):
    """사용자 표시 이름/메모 저장 (누가 쓰는 아이디인지 식별용)."""
    if username not in CREDENTIALS:
        return redirect(url_for('admin_users', error='존재하지 않는 계정입니다.'))
    rec = CREDENTIALS[username]
    if not isinstance(rec, dict):
        return redirect(url_for('admin_users', error='잘못된 계정 형식입니다.'))
    name = (request.form.get('name') or '').strip()[:50]
    rec['name'] = name
    _save_credentials()
    return redirect(url_for('admin_users', msg=f'{username} 이름 저장: {name or "(비움)"}'))


@app.route('/admin/users/<username>/delete', methods=['POST'])
@require_permission('users.manage')
def admin_delete_user(username):
    if username == session.get('username'):
        return redirect(url_for('admin_users', error='자기 자신은 삭제할 수 없습니다.'))
    if username not in CREDENTIALS:
        return redirect(url_for('admin_users', error='존재하지 않는 계정입니다.'))
    # 최소 1명의 관리자는 유지
    if _is_admin(username):
        admin_count = sum(1 for u in CREDENTIALS if _is_admin(u))
        if admin_count <= 1:
            return redirect(url_for('admin_users', error='마지막 관리자는 삭제할 수 없습니다.'))
    del CREDENTIALS[username]
    _save_credentials()
    return redirect(url_for('admin_users', msg=f'계정 삭제됨: {username}'))


@app.route('/admin/users/<username>/reset', methods=['POST'])
@require_permission('users.manage')
def admin_reset_password(username):
    new_pw = request.form.get('new_password', '')
    if username not in CREDENTIALS:
        return redirect(url_for('admin_users', error='존재하지 않는 계정입니다.'))
    if len(new_pw) < 6:
        return redirect(url_for('admin_users', error='비밀번호는 6자 이상이어야 합니다.'))
    CREDENTIALS[username]['password'] = generate_password_hash(new_pw)
    _save_credentials()
    return redirect(url_for('admin_users', msg=f'{username} 비밀번호가 재설정되었습니다.'))


@app.route('/admin/users/<username>/reset-2fa', methods=['POST'])
@require_permission('users.manage')
def admin_reset_2fa(username):
    """사용자의 2FA(OTP) 초기화 — 기기 분실 등. 다음 로그인 시 재등록하게 됨."""
    rec = _user_rec(username)
    if rec is None:
        return redirect(url_for('admin_users', error='존재하지 않는 계정입니다.'))
    rec.pop('totp_secret', None)
    rec['totp_enabled'] = False
    _save_credentials()
    return redirect(url_for('admin_users',
                            msg=f'{username}의 2FA(OTP)가 초기화되었습니다. 다음 로그인 시 재등록합니다.'))


@app.route('/admin/users/<username>/toggle-admin', methods=['POST'])
@require_permission('users.manage')
def admin_toggle_admin(username):
    # 권한 상승 차단: 관리자 권한 부여/해제는 시스템관리자(is_admin)만 가능.
    # users.manage 만 가진 계정이 다른 계정을 관리자로 승격시키는 우회로를 막는다.
    if not _is_admin(session.get('username')):
        return redirect(url_for('admin_users', error='관리자 권한 변경은 시스템관리자만 할 수 있습니다.'))
    if username == session.get('username'):
        return redirect(url_for('admin_users', error='자기 자신의 권한은 변경할 수 없습니다.'))
    if username not in CREDENTIALS:
        return redirect(url_for('admin_users', error='존재하지 않는 계정입니다.'))
    rec = CREDENTIALS[username]
    if isinstance(rec, str):
        rec = {'password': rec, 'is_admin': False}
    new_val = not bool(rec.get('is_admin'))
    # 마지막 관리자 보호
    if not new_val:
        admin_count = sum(1 for u in CREDENTIALS if _is_admin(u))
        if admin_count <= 1:
            return redirect(url_for('admin_users', error='마지막 관리자의 권한은 해제할 수 없습니다.'))
    rec['is_admin'] = new_val
    CREDENTIALS[username] = rec
    _save_credentials()
    label = '부여' if new_val else '해제'
    return redirect(url_for('admin_users', msg=f'{username} 관리자 권한 {label}'))


@app.route('/admin/users/<username>/companies', methods=['GET'])
@require_permission('users.manage')
def admin_get_user_companies(username):
    if username not in CREDENTIALS:
        return jsonify({'error': '존재하지 않는 계정입니다.'}), 404
    rec = CREDENTIALS[username]
    return jsonify({'companies': rec.get('assigned_companies', []) if isinstance(rec, dict) else []})


@app.route('/admin/users/<username>/companies', methods=['POST'])
@require_permission('users.manage')
def admin_set_user_companies(username):
    if username not in CREDENTIALS:
        return jsonify({'error': '존재하지 않는 계정입니다.'}), 404
    if _is_admin(username):
        return jsonify({'error': '관리자 계정에는 담당 회사를 지정할 수 없습니다.'}), 400
    data = request.get_json(silent=True) or {}
    companies = [str(c).strip() for c in data.get('companies', []) if str(c).strip()]
    rec = CREDENTIALS[username]
    if not isinstance(rec, dict):
        rec = {'password': rec, 'is_admin': False, 'assigned_companies': []}
    rec['assigned_companies'] = companies
    CREDENTIALS[username] = rec
    _save_credentials()
    return jsonify({'ok': True, 'companies': companies})


@app.route('/admin/users/<username>/groups', methods=['GET'])
@require_permission('users.manage')
def admin_get_user_groups(username):
    if username not in CREDENTIALS:
        return jsonify({'error': '존재하지 않는 계정입니다.'}), 404
    rec = CREDENTIALS[username]
    return jsonify({'groups': rec.get('assigned_groups', []) if isinstance(rec, dict) else []})


@app.route('/admin/users/<username>/groups', methods=['POST'])
@require_permission('users.manage')
def admin_set_user_groups(username):
    """사용자의 담당 연결그룹 지정 — 해당 그룹의 연결실행·조회·분개업로드 권한 부여."""
    if username not in CREDENTIALS:
        return jsonify({'error': '존재하지 않는 계정입니다.'}), 404
    if _is_admin(username):
        return jsonify({'error': '관리자 계정은 모든 그룹에 접근 가능하여 담당 그룹 지정이 불필요합니다.'}), 400
    data = request.get_json(silent=True) or {}
    valid_ids = {g.get('id') for g in consol_list_groups()}
    group_ids = [str(g).strip() for g in data.get('groups', []) if str(g).strip() in valid_ids]
    rec = CREDENTIALS[username]
    if not isinstance(rec, dict):
        rec = {'password': rec, 'is_admin': False, 'assigned_companies': []}
    rec['assigned_groups'] = group_ids
    CREDENTIALS[username] = rec
    _save_credentials()
    return jsonify({'ok': True, 'groups': group_ids})


@app.route('/admin/all-companies', methods=['GET'])
@require_permission('users.manage')
def admin_all_companies():
    """시스템에 등록된 모든 회사명 목록 (업로드 파일 기준)."""
    seen = {}
    for f in uploaded_files:
        co = (f.get('company') or '').strip()
        if co:
            seen[_norm_company_name(co)] = co
    # 회사 마스터(업로드 대상 회사목록)도 포함 — 비활성 회사까지 전부
    for n in _company_required_names(active_only=False):
        seen.setdefault(_norm_company_name(n), n)
    return jsonify({'companies': sorted(seen.values())})


# ─── 권한그룹 관리 ───────────────────────────────────────────────────────────

@app.route('/admin/permission-groups')
@require_permission('users.manage')
def admin_permission_groups_page():
    """권한그룹 관리 페이지."""
    return render_template('admin_permission_groups.html',
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/admin/permission-groups/data', methods=['GET'])
@require_permission('users.manage')
def admin_permission_groups_list():
    """권한그룹 정의 + 사용자 매핑 조회."""
    data = _load_permission_groups()
    # 그룹별 소속 사용자 수
    user_count_by_group = {}
    for u, rec in CREDENTIALS.items():
        if not isinstance(rec, dict):
            continue
        gid = _user_permission_group_id(u)
        user_count_by_group[gid] = user_count_by_group.get(gid, 0) + 1
    return jsonify({
        'ok': True,
        'definitions': data.get('definitions', []),
        'groups': data.get('groups', {}),
        'user_count_by_group': user_count_by_group,
    })


@app.route('/admin/permission-groups', methods=['POST'])
@require_permission('users.manage')
def admin_permission_groups_create():
    """신규 권한그룹 생성. body: {id, name, perms: {key: bool}}."""
    # 권한 체계 자체(권한그룹 정의)의 변경은 시스템관리자만 가능 — users.manage 계정이
    # 자기 그룹 권한을 임의로 켜서 전체 기능을 얻는 권한 상승을 차단.
    if not _is_admin(session.get('username')):
        return jsonify({'error': '권한그룹 관리는 시스템관리자만 할 수 있습니다.'}), 403
    body = request.get_json(silent=True) or {}
    gid = (body.get('id') or '').strip()
    name = (body.get('name') or '').strip()
    if not gid or not name:
        return jsonify({'error': 'id, name 은 필수입니다.'}), 400
    if not gid.replace('_', '').isalnum():
        return jsonify({'error': 'id 는 영문/숫자/언더스코어만 허용됩니다.'}), 400
    data = _load_permission_groups(force=True)
    groups = data.get('groups') or {}
    if gid in groups:
        return jsonify({'error': '이미 존재하는 ID 입니다.'}), 400
    # 정의된 권한 키만 받음 — 그 외는 무시
    valid_keys = {d['key'] for d in (data.get('definitions') or [])}
    perms_in = body.get('perms') or {}
    perms = {k: bool(perms_in.get(k)) for k in valid_keys}
    groups[gid] = {'name': name, 'system': False, 'perms': perms}
    data['groups'] = groups
    _save_permission_groups(data)
    return jsonify({'ok': True, 'id': gid})


@app.route('/admin/permission-groups/<gid>', methods=['PUT', 'POST'])
@require_permission('users.manage')
def admin_permission_groups_update(gid):
    """권한그룹 수정. body: {name?, perms?}. system 그룹은 perms 변경 가능, name 변경 가능."""
    if not _is_admin(session.get('username')):
        return jsonify({'error': '권한그룹 관리는 시스템관리자만 할 수 있습니다.'}), 403
    body = request.get_json(silent=True) or {}
    data = _load_permission_groups(force=True)
    groups = data.get('groups') or {}
    if gid not in groups:
        return jsonify({'error': '존재하지 않는 권한그룹'}), 404
    g = groups[gid]
    if 'name' in body:
        new_name = (body.get('name') or '').strip()
        if not new_name:
            return jsonify({'error': '이름은 비울 수 없습니다.'}), 400
        g['name'] = new_name
    if 'perms' in body:
        valid_keys = {d['key'] for d in (data.get('definitions') or [])}
        perms_in = body.get('perms') or {}
        g['perms'] = {k: bool(perms_in.get(k)) for k in valid_keys}
    groups[gid] = g
    data['groups'] = groups
    _save_permission_groups(data)
    return jsonify({'ok': True})


@app.route('/admin/permission-groups/<gid>', methods=['DELETE'])
@require_permission('users.manage')
def admin_permission_groups_delete(gid):
    """권한그룹 삭제. system 그룹은 삭제 불가, 사용자가 매핑되어 있어도 불가."""
    if not _is_admin(session.get('username')):
        return jsonify({'error': '권한그룹 관리는 시스템관리자만 할 수 있습니다.'}), 403
    data = _load_permission_groups(force=True)
    groups = data.get('groups') or {}
    if gid not in groups:
        return jsonify({'error': '존재하지 않는 권한그룹'}), 404
    if groups[gid].get('system'):
        return jsonify({'error': '시스템 기본 권한그룹은 삭제할 수 없습니다.'}), 400
    in_use = [u for u, rec in CREDENTIALS.items()
              if isinstance(rec, dict) and _user_permission_group_id(u) == gid]
    if in_use:
        return jsonify({
            'error': f'이 권한그룹을 사용 중인 사용자가 있어 삭제할 수 없습니다 ({len(in_use)}명). '
                     '먼저 사용자들의 권한그룹을 변경하세요.',
            'in_use_users': in_use,
        }), 400
    del groups[gid]
    data['groups'] = groups
    _save_permission_groups(data)
    return jsonify({'ok': True})


@app.route('/admin/users/<username>/permission-group', methods=['POST'])
@require_permission('users.manage')
def admin_set_user_permission_group(username):
    """사용자의 권한그룹 변경."""
    if username not in CREDENTIALS:
        return jsonify({'error': '존재하지 않는 계정입니다.'}), 404
    body = request.get_json(silent=True) or {}
    new_gid = (body.get('permission_group') or '').strip()
    pg_data = _load_permission_groups()
    if new_gid not in (pg_data.get('groups') or {}):
        return jsonify({'error': '존재하지 않는 권한그룹'}), 400
    # 권한 상승 차단:
    #  - 비관리자는 자기 자신의 권한그룹을 바꿀 수 없음(자가 승격 방지).
    #  - 시스템관리자 그룹으로의 변경은 관리자(is_admin)만 가능.
    caller_is_admin = _is_admin(session.get('username'))
    if not caller_is_admin and username == session.get('username'):
        return jsonify({'error': '자기 자신의 권한그룹은 변경할 수 없습니다.'}), 403
    if new_gid == 'system_admin' and not caller_is_admin:
        return jsonify({'error': '시스템관리자 권한 부여는 시스템관리자만 할 수 있습니다.'}), 403
    rec = CREDENTIALS[username]
    if not isinstance(rec, dict):
        rec = {'password': rec, 'is_admin': False, 'assigned_companies': []}
    # 시스템관리자 그룹을 떠나는 경우, 최소 1명 보장
    cur_gid = _user_permission_group_id(username)
    if cur_gid == 'system_admin' and new_gid != 'system_admin':
        admin_count = sum(
            1 for u, r in CREDENTIALS.items()
            if isinstance(r, dict) and _user_permission_group_id(u) == 'system_admin'
        )
        if admin_count <= 1:
            return jsonify({'error': '시스템관리자가 최소 1명은 유지되어야 합니다.'}), 400
    rec['permission_group'] = new_gid
    # legacy is_admin 동기화: system_admin이면 True, 그 외 False
    rec['is_admin'] = (new_gid == 'system_admin')
    CREDENTIALS[username] = rec
    _save_credentials()
    return jsonify({'ok': True, 'permission_group': new_gid})


# ─── WCE 본사 입력 (132행 이후 6개 테이블) ───────────────────────────────────

@app.route('/admin/wce')
@require_permission('wce.manage')
def admin_wce_index():
    """연도/회사 선택 화면. 입력 상태(입력완료/미입력)를 함께 표시.
    담당회사 제한이 있는 사용자에게는 본인 담당 회사 + 동일 연결그룹 동료 회사만 노출."""
    year = request.args.get('year') or YEARS_DATA.get('default')
    if not _valid_year(year):
        year = YEARS_DATA.get('default')

    uname = session.get('username')

    # 해당 연도 업로드된 회사 목록 (담당회사 제한 적용)
    companies = sorted({
        (f.get('company') or '').strip()
        for f in uploaded_files
        if f.get('year') == year and (f.get('company') or '').strip()
        and _can_access_company(uname, f.get('company') or '')
    })

    # 입력 상태 + 미입력 셀 카운트
    wce_data = _load_wce()
    rows = []
    for co in companies:
        rec = wce_data.get(_wce_key(year, co))
        # 미입력 검출용: 현재 저장된 환산값 + 로컬값
        local_info = _wce_local_full_for(year, co)
        current_tables = (rec or {}).get('tables') or wce_empty_overrides()
        missing = _compute_wce_missing(local_info['local'], local_info['fx_avg'], current_tables)
        rows.append({
            'company': co,
            'has_data': bool(rec),
            'has_local': bool(local_info['local']),
            'currency': local_info['currency'],
            'updated_at': (rec or {}).get('updated_at', ''),
            'updated_by': (rec or {}).get('updated_by', ''),
            'missing_count': missing['count'],
        })

    return render_template('wce_list.html',
                           year=year,
                           years=YEARS_DATA['years'],
                           rows=rows,
                           username=session.get('username'))


@app.route('/admin/wce/<year>/<path:company>', methods=['GET'])
@require_permission('wce.manage')
def admin_wce_edit(year, company):
    if not _valid_year(year):
        return f'유효하지 않은 결산기간: {year}', 400
    if not _can_access_company(session.get('username'), company):
        return f'{company} 회사 WCE에 접근 권한이 없습니다.', 403
    overrides = _get_wce_for(year, company)
    auto_cells_set = {f'{tid}:{code}:{rk}' for (tid, code, rk) in overrides.get('auto_cells', [])}
    missing_set = {f'{c["table_id"]}:{c["code"]}:{c["row_key"]}' for c in overrides['missing']['cells']}
    return render_template('wce_input.html',
                           year=year, company=company,
                           tables=WCE_TABLES,
                           values=overrides['tables'],
                           summary=overrides['summary'],
                           meta=overrides['meta'],
                           is_first_year=overrides['is_first_year'],
                           is_new_company=overrides.get('is_new_company', False),
                           prior_meta=overrides['prior_meta'],
                           auto_cells_set=auto_cells_set,
                           auto_re_meta=overrides['auto_re_meta'],
                           local_lookup=overrides['local_lookup'],
                           currency=overrides['currency'],
                           fx_avg=overrides['fx_avg'],
                           missing=overrides['missing'],
                           missing_set=missing_set,
                           has_local=overrides['has_local'],
                           locked=_is_locked(year),
                           username=session.get('username'))


@app.route('/admin/wce/<year>/<path:company>', methods=['POST'])
@require_permission('wce.manage')
def admin_wce_save(year, company):
    if not _valid_year(year):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    if _is_locked(year):
        return jsonify({'error': f'{year} 결산기간은 마감되어 자본입력(WCE)을 저장할 수 없습니다. (수정하려면 결산기간 관리에서 마감 해제)'}), 403
    if not _can_access_company(session.get('username'), company):
        return jsonify({'error': f'{company} 회사 WCE에 접근 권한이 없습니다.'}), 403
    payload = request.get_json(silent=True) or {}

    def _to_num(v):
        if v in (None, ''):
            return 0
        try:
            return float(str(v).replace(',', '').strip())
        except Exception:
            return 0

    # 테이블 값 정제 (스키마에 정의된 코드/행만 저장)
    clean_tables = {}
    raw_tables = payload.get('tables') or {}
    is_first_year = (year == WCE_FIRST_YEAR)
    prior_year = _prior_q4_period(year)

    # 신규 편입 회사 감지 (전년 패키지 파일 유무)
    target_norm = _norm_company_name(company)
    is_new_company = False
    if not is_first_year and prior_year:
        is_new_company = not any(
            f.get('year') == prior_year
            and _norm_company_name(f.get('company', '')) == target_norm
            for f in uploaded_files
        )

    prior_endings_by_table = {}
    if not is_first_year and prior_year and not is_new_company:
        prior_rec = _load_wce().get(_wce_key(prior_year, company)) or {}
        prior_tables = prior_rec.get('tables') or {}
        for t in WCE_TABLES:
            prior_endings_by_table[str(t['id'])] = _compute_table_ending(
                t, prior_tables.get(str(t['id'])) or {}
            )

    # 5번 이익잉여금의 자동 RE 셀 (당기순이익/보험수리적손익/R/E조정) — 항상 추출값으로 덮어쓰기
    auto_re = _wce_auto_re_cells_for(year, company)

    for t in WCE_TABLES:
        tid = str(t['id'])
        col_codes = {c['code'] for c in t['columns']}
        row_keys = {r['key'] for r in t['rows']}
        clean = {}
        for code, row_dict in (raw_tables.get(tid) or {}).items():
            if code not in col_codes:
                continue
            clean[code] = {
                k: _to_num(v) for k, v in (row_dict or {}).items()
                if k in row_keys
            }
            # 비-첫해 기초금액: 자동값(prior Q4 기말)이 의미있을 때만 덮어쓰기
            # → 자동값 0이면 사용자 입력값 보존 (전년 데이터 비어있는 셀)
            if not is_first_year:
                auto_beg = (prior_endings_by_table.get(tid) or {}).get(code, 0)
                if auto_beg:
                    clean[code]['기초금액'] = auto_beg

            # 5번 테이블 자동 RE 셀은 항상 패키지 추출값으로 덮어쓰기
            if tid == '5' and code in auto_re:
                for auto_row_key, auto_val in auto_re[code].items():
                    if auto_row_key in row_keys:
                        clean[code][auto_row_key] = auto_val
        # 5번 이익잉여금 특별 처리:
        #   3500104 기초 = 전년 3500104 기말 + 전년 3500105 기말 (합산값이 있을 때만)
        #   3500105 기초 = 0 (Current Net Income은 매년 리셋)
        if not is_first_year and tid == '5':
            t5_endings = prior_endings_by_table.get('5') or {}
            merged_104 = (t5_endings.get('3500104', 0) or 0) + (t5_endings.get('3500105', 0) or 0)
            if merged_104:
                clean.setdefault('3500104', {row['key']: 0 for row in t['rows']})['기초금액'] = merged_104
            clean.setdefault('3500105', {row['key']: 0 for row in t['rows']})['기초금액'] = 0
        clean_tables[tid] = clean

    # 저장
    data = _load_wce()
    data[_wce_key(year, company)] = {
        'year': year,
        'company': company,
        'tables': clean_tables,
        'summary': {},
        'updated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'updated_by': session.get('username') or '',
    }
    _save_wce(data)
    return jsonify({'ok': True, 'updated_at': data[_wce_key(year, company)]['updated_at']})


@app.route('/admin/wce/<year>/<path:company>', methods=['DELETE'])
@require_permission('wce.manage')
def admin_wce_delete(year, company):
    if _is_locked(year):
        return jsonify({'error': f'{year} 결산기간은 마감되어 자본입력(WCE)을 삭제할 수 없습니다. (마감 해제 후 가능)'}), 403
    if not _can_access_company(session.get('username'), company):
        return jsonify({'error': f'{company} 회사 WCE에 접근 권한이 없습니다.'}), 403
    data = _load_wce()
    key = _wce_key(year, company)
    if key in data:
        del data[key]
        _save_wce(data)
    return jsonify({'ok': True})


# ─── WCE 회사별 합산 ──────────────────────────────────────────────────────────

@app.route('/admin/wce/aggregate')
@require_permission('wce.manage')
def admin_wce_aggregate_page():
    """WCE 회사별 합산 페이지 (HTML)."""
    years_list = YEARS_DATA.get('years', [])
    year = (request.args.get('year') or '').strip()
    if not year or not _valid_year(year):
        year = YEARS_DATA.get('default') or (years_list[0] if years_list else '')
    return render_template(
        'wce_aggregate.html',
        year=year,
        years=years_list,
        username=session.get('username'),
    )


@app.route('/admin/wce/aggregate/data')
@require_permission('wce.manage')
def admin_wce_aggregate_data():
    """WCE 합산 데이터 (JSON).
    Query params:
      year=YYYY-NQ   (필수)
      ids=<JSON list of file ids>  (선택; 미지정 시 해당 연도 전체)

    반환:
      {
        'year': str,
        'companies': [{'id', 'company', 'currency', 'fx_avg', 'has_wce'}, ...],
        'tables': [
          {
            'id': 1, 'title_ko': '자본금', 'title_en': '...',
            'columns': [{'code','name'}],
            'rows': [{'key','name_en'}],
            'cells': {
              '<code>::<row_key>': {
                'by_company': {'<company>': {'local': float, 'krw': float}},
                'total_krw': float,
              }
            },
            'ending': {  # 자동 계산된 기말금액 (환산효과 포함)
              '<code>': {
                'by_company': {'<company>': {'local': float, 'krw': float}},
                'total_krw': float,
              }
            },
          },
          ...
        ]
      }
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효하지 않은 기간'}), 400

    ids_arg = request.args.get('ids')
    selected_ids = None
    if ids_arg:
        try:
            selected_ids = set(json.loads(ids_arg))
        except Exception:
            selected_ids = None

    # 대상 회사 결정 (중복 제거 — 같은 회사 다중 업로드 시 최신만)
    uname = session.get('username')
    seen = set()
    targets = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        if selected_ids is not None and f.get('id') not in selected_ids:
            continue
        company = f.get('company')
        if not company:
            continue
        # 담당회사 제한 적용 (연결담당자는 본인 그룹 회사만)
        if not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        ex = f.get('extracted') or {}
        targets.append({
            'id': f.get('id'),
            'company': company,
            'currency': ex.get('currency') or 'KRW',
            'fx_avg': ex.get('fx_avg') or 1.0,
        })
    targets.sort(key=lambda x: x['company'])

    # 회사별 WCE 데이터 및 로컬값을 한 번씩만 미리 캐싱
    wce_all = _load_wce()
    company_data = {}
    for co in targets:
        cname = co['company']
        rec = _get_wce_for(year, cname)  # 자동 채움 + 기초 자동 등 모두 반영된 값
        local_info = _wce_local_full_for(year, cname)
        company_data[cname] = {
            'tables': rec.get('tables') or {},
            'local': local_info.get('local') or {},
            'has_wce': bool(wce_all.get(_wce_key(year, cname))),
        }

    # 회사별 has_wce 표시
    for co in targets:
        co['has_wce'] = company_data[co['company']]['has_wce']

    # 각 테이블 셀별 집계
    out_tables = []
    for t in WCE_TABLES:
        tid = str(t['id'])
        cells = {}
        for col in t['columns']:
            code = col['code']
            for row in t['rows']:
                rk = row['key']
                cell_key = f'{code}::{rk}'
                by_company = {}
                total_krw = 0.0
                for co in targets:
                    cname = co['company']
                    cd = company_data[cname]
                    krw = ((cd['tables'].get(tid) or {}).get(code) or {}).get(rk, 0) or 0
                    local_v = _lookup_local(cd['local'], int(tid), code, rk)
                    by_company[cname] = {
                        'local': float(local_v or 0),
                        'krw':   float(krw or 0),
                    }
                    total_krw += float(krw or 0)
                cells[cell_key] = {
                    'by_company': by_company,
                    'total_krw': total_krw,
                }

        # 기말금액 자동 계산 (환산효과 포함 — 수기 단수 조정 반영, 평소 0)
        ending = {}
        for col in t['columns']:
            code = col['code']
            ending_co = {}
            ending_total = 0.0
            for co in targets:
                cname = co['company']
                local_sum = 0.0
                krw_sum = 0.0
                for row in t['rows']:
                    cell = cells.get(f'{code}::{row["key"]}', {})
                    bc = (cell.get('by_company') or {}).get(cname, {})
                    local_sum += bc.get('local', 0) or 0
                    krw_sum   += bc.get('krw',   0) or 0
                ending_co[cname] = {'local': local_sum, 'krw': krw_sum}
                ending_total += krw_sum
            ending[code] = {
                'by_company': ending_co,
                'total_krw':  ending_total,
            }

        out_tables.append({
            'id':      t['id'],
            'title_ko': t['title_ko'],
            'title_en': t['title_en'],
            'columns':  t['columns'],
            'rows':     t['rows'],
            'cells':    cells,
            'ending':   ending,
        })

    return jsonify({
        'year': year,
        'companies': targets,
        'tables': out_tables,
    })


# ─── 패키지 조회 ────────────────────────────────────────────────────────────
# 업로드 시 추출해 둔 BS / PL_MF 값(extracted.sheets)을 그대로 조회한다 — 파일을 다시 열지 않음.
# value = 원화 환산값(BS 기말환율·PL 평균환율), local_value = 현지통화 원본.

_PQ_SHEETS = (('BS', '재무상태표'), ('PL_MF', '손익계산서'))


def _latest_files_by_company(period, uname):
    """해당 기간에 업로드된 패키지 중 회사별 최신 1개 → {정규화 회사명: entry}."""
    out = {}
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != period:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        out.setdefault(_norm_company_name(company), f)
    return out


def _package_query_accounts(uname):
    """조회 가능한 패키지들에 나오는 BS·PL 계정 목록 (시트 순서 유지, 최근 기간 이름 우선)."""
    accounts = {}
    for f in sorted(uploaded_files, key=lambda x: _period_sort_key(x.get('year')), reverse=True):
        if not f.get('company') or not _can_access_company(uname, f.get('company')):
            continue
        sheets = (f.get('extracted') or {}).get('sheets') or {}
        for sheet, _ in _PQ_SHEETS:
            for code, e in (sheets.get(sheet) or {}).items():
                if code not in accounts:
                    accounts[code] = {'code': code, 'sheet': sheet,
                                      'kor': e.get('kor') or '', 'eng': e.get('eng') or ''}
    order = {s: i for i, (s, _) in enumerate(_PQ_SHEETS)}
    return sorted(accounts.values(), key=lambda a: (order[a['sheet']], a['code']))


@app.route('/package-query/account-change')
@require_permission('package.query')
def package_query_account_change_page():
    """패키지 조회 › 계정별 증감."""
    uname = session.get('username')
    years_list = YEARS_DATA.get('years', [])   # 최신순
    base = (request.args.get('base') or '').strip()
    if not _valid_year(base):
        base = YEARS_DATA.get('default') or (years_list[0] if years_list else '')
    older = [y for y in years_list if _period_sort_key(y) < _period_sort_key(base)]
    compare = older[0] if older else ''
    return render_template(
        'package_query_account.html',
        years=years_list, base=base, compare=compare,
        accounts=_package_query_accounts(uname),
        sheet_labels=dict(_PQ_SHEETS),
        username=uname,
    )


def _account_change_compute(args, uname):
    """계정별 증감 결과 계산 (화면 JSON·엑셀 공용).
    반환: (result, None) 또는 (None, (오류메시지, HTTP 상태))."""
    base = (args.get('base') or '').strip()
    compare = (args.get('compare') or '').strip()
    code = (args.get('code') or '').strip()
    if not _valid_year(base) or not _valid_year(compare):
        return None, ('유효한 결산기간을 선택해주세요.', 400)
    if base == compare:
        return None, ('기준 기간과 비교 기간이 같습니다.', 400)
    if not code:
        return None, ('계정을 선택해주세요.', 400)

    def _pick(entry):
        """entry 에서 계정 값 → (시트, 계정정보) 또는 (None, None)."""
        sheets = ((entry or {}).get('extracted') or {}).get('sheets') or {}
        for sheet, _ in _PQ_SHEETS:
            acc = (sheets.get(sheet) or {}).get(code)
            if acc is not None:
                return sheet, acc
        return None, None

    base_files = _latest_files_by_company(base, uname)
    cmp_files = _latest_files_by_company(compare, uname)

    # 회사 마스터 순서로 정렬, 마스터에 없는 회사는 뒤에 이름순
    master_rank = {_norm_company_name(c.get('name')): i
                   for i, c in enumerate(_load_company_master().get('companies') or [])}

    rows = []
    acc_info = {'code': code, 'sheet': None, 'kor': '', 'eng': ''}
    for norm in set(base_files) | set(cmp_files):
        fb, fc = base_files.get(norm), cmp_files.get(norm)
        sb, ab = _pick(fb)
        sc, ac = _pick(fc)
        for s, a in ((sb, ab), (sc, ac)):
            if a is not None and not acc_info['sheet']:
                acc_info.update(sheet=s, kor=a.get('kor') or '', eng=a.get('eng') or '')
        exb = (fb or {}).get('extracted') or {}
        exc = (fc or {}).get('extracted') or {}

        def _side(f, ex, a):
            if f is None:
                return {'status': 'missing'}          # 해당 기간 패키지 미업로드
            if a is None:
                return {'status': 'no_account', 'local': 0.0, 'krw': 0.0,
                        'currency': ex.get('currency') or 'KRW'}
            return {'status': 'ok',
                    'local': float(a.get('local_value') or 0),
                    'krw': float(a.get('value') or 0),
                    'currency': ex.get('currency') or 'KRW'}

        rows.append({
            'company': (fb or fc).get('company'),
            'base': _side(fb, exb, ab),
            'compare': _side(fc, exc, ac),
            '_rank': master_rank.get(norm, 10**6),
        })
    if not acc_info['sheet']:
        return None, (f'{base}·{compare} 패키지에 {code} 계정이 없습니다.', 404)
    rows.sort(key=lambda r: (r.pop('_rank'), r['company'] or ''))

    return {
        'base': base, 'compare': compare,
        'account': acc_info,
        'sheet_label': dict(_PQ_SHEETS).get(acc_info['sheet'] or '', ''),
        'rows': rows,
    }, None


@app.route('/package-query/account-change/data')
@require_permission('package.query')
def package_query_account_change_data():
    """두 기간의 회사별 계정 금액(현지통화·원화)과 증감."""
    result, err = _account_change_compute(request.args, session.get('username'))
    if err:
        return jsonify({'error': err[0]}), err[1]
    return jsonify(result)


@app.route('/package-query/account-change/excel')
@require_permission('package.query')
def package_query_account_change_excel():
    """계정별 증감 결과를 엑셀로. hide_zero=1 이면 두 기간 모두 0인 회사 제외 (화면과 동일)."""
    result, err = _account_change_compute(request.args, session.get('username'))
    if err:
        return err[0], err[1]
    hide_zero = request.args.get('hide_zero') == '1'
    wb = _account_change_workbook(result, hide_zero)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    acc = result['account']
    return send_file(
        buf, as_attachment=True,
        download_name=f"계정별증감_{acc['code']}_{result['compare']}_{result['base']}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


def _account_change_workbook(result, hide_zero):
    """계정별 증감 화면과 같은 표를 엑셀로. 증감·증감률·합계는 수식으로 둔다."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    acc = result['account']
    base, compare = result['base'], result['compare']
    wb = Workbook()
    ws = wb.active
    ws.title = '계정별 증감'

    font = Font(name='맑은 고딕', size=10)
    bold = Font(name='맑은 고딕', size=10, bold=True)
    hdr_font = Font(name='맑은 고딕', size=10, bold=True, color='1F3864')
    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    fill_hdr = PatternFill('solid', start_color='EEF2F7')
    fill_local = PatternFill('solid', start_color='EEF5E6')
    fill_krw = PatternFill('solid', start_color='E6EEFC')
    fill_tot = PatternFill('solid', start_color='F2F2F2')
    na_font = Font(name='맑은 고딕', size=9, color='94A3B8')
    FMT_LOCAL = '#,##0.00;[Red]-#,##0.00;0'
    FMT_KRW = '#,##0;[Red]-#,##0;0'
    FMT_DELTA = '+#,##0;[Red]-#,##0;0'
    FMT_DELTA_LOCAL = '+#,##0.00;[Red]-#,##0.00;0'
    FMT_PCT = '+0.0%;[Red]-0.0%;0.0%'

    ws['A1'] = '계정별 증감'
    ws['A1'].font = Font(name='맑은 고딕', size=14, bold=True, color='1F3864')
    ws['A2'] = f"계정: {acc['code']} {acc.get('kor') or ''}" + (f" ({acc['eng']})" if acc.get('eng') else '') \
        + (f" · {result.get('sheet_label')}" if result.get('sheet_label') else '')
    ws['A3'] = f'비교 기간 {compare} → 기준 기간 {base}  (증감 = 기준 − 비교)'
    ws['A2'].font = ws['A3'].font = font

    # 헤더 (5~6행)
    h1, h2 = 5, 6
    heads = [('A', '회사'), ('B', '통화')]
    for col, text in heads:
        ws[f'{col}{h1}'] = text
        ws.merge_cells(f'{col}{h1}:{col}{h2}')
    ws[f'C{h1}'] = '현지통화'
    ws.merge_cells(f'C{h1}:E{h1}')
    ws[f'F{h1}'] = '원화 (KRW)'
    ws.merge_cells(f'F{h1}:I{h1}')
    for col, text in zip('CDEFGHI', [compare, base, '증감', compare, base, '증감', '증감률']):
        ws[f'{col}{h2}'] = text
    for r in (h1, h2):
        for ci in range(1, 10):
            c = ws.cell(r, ci)
            c.font = hdr_font
            c.alignment = center
            c.border = border
            c.fill = fill_local if 3 <= ci <= 5 else fill_krw if ci >= 6 else fill_hdr

    def _is_zero(s):
        return s['status'] != 'ok' or (abs(s.get('local') or 0) < 1e-9 and abs(s.get('krw') or 0) < 0.5)

    r = h2 + 1
    first = r
    both_rows = []      # 두 기간 모두 제출한 행 — 합계 대상
    for row in result['rows']:
        b, c = row['base'], row['compare']
        if hide_zero and _is_zero(b) and _is_zero(c):
            continue
        has_b, has_c = b['status'] != 'missing', c['status'] != 'missing'
        cur_b, cur_c = b.get('currency'), c.get('currency')
        ws.cell(r, 1, row['company'])
        ws.cell(r, 2, f'{cur_c}→{cur_b}' if (cur_b and cur_c and cur_b != cur_c) else (cur_b or cur_c or ''))
        for ci in range(1, 10):
            ws.cell(r, ci).border = border
            ws.cell(r, ci).font = font
        ws.cell(r, 2).alignment = Alignment(horizontal='center')
        for col, side, has, key, fmt in (('C', c, has_c, 'local', FMT_LOCAL), ('D', b, has_b, 'local', FMT_LOCAL),
                                        ('F', c, has_c, 'krw', FMT_KRW), ('G', b, has_b, 'krw', FMT_KRW)):
            cell = ws[f'{col}{r}']
            if has:
                v = side.get(key) or 0
                cell.value = round(v) if key == 'krw' else v
                cell.number_format = fmt
            else:
                cell.value = '미업로드'
                cell.font = na_font
                cell.alignment = Alignment(horizontal='right')
        if has_b and has_c:
            if cur_b == cur_c:
                ws[f'E{r}'] = f'=D{r}-C{r}'
                ws[f'E{r}'].number_format = FMT_DELTA_LOCAL
            ws[f'H{r}'] = f'=G{r}-F{r}'
            ws[f'H{r}'].number_format = FMT_DELTA
            ws[f'I{r}'] = f'=IF(ABS(F{r})<0.5,"",H{r}/ABS(F{r}))'
            ws[f'I{r}'].number_format = FMT_PCT
            both_rows.append(r)
        r += 1
    last = r - 1

    # 합계 — 두 기간 모두 제출한 회사만 (화면과 동일)
    ws.cell(r, 1, '합계' if len(both_rows) == (last - first + 1) else f'합계 (두 기간 모두 제출한 {len(both_rows)}개사)')
    if both_rows:
        # 미업로드 칸은 문자열이므로 F·G 가 모두 숫자인 행 = 두 기간 모두 제출한 회사
        for col in ('F', 'G'):
            ws[f'{col}{r}'] = (f'=SUMPRODUCT(ISNUMBER(F{first}:F{last})*ISNUMBER(G{first}:G{last}),'
                               f'{col}{first}:{col}{last})')
            ws[f'{col}{r}'].number_format = FMT_KRW
        ws[f'H{r}'] = f'=G{r}-F{r}'
        ws[f'H{r}'].number_format = FMT_DELTA
        ws[f'I{r}'] = f'=IF(ABS(F{r})<0.5,"",H{r}/ABS(F{r}))'
        ws[f'I{r}'].number_format = FMT_PCT
    for ci in range(1, 10):
        cell = ws.cell(r, ci)
        cell.font = bold
        cell.fill = fill_tot
        cell.border = border

    notes = [
        '· 원화 금액은 패키지 업로드(또는 재분석) 시점 환율로 환산된 값입니다 (재무상태표=기말환율, 손익계산서=평균환율).',
        '· 손익계산서 계정은 분기 누적 금액입니다 (예: 2Q 누적 − 1Q 누적 = 2분기 발생분).',
        '· 현지통화 합계는 통화가 섞여 있어 표시하지 않습니다. "미업로드" 회사는 원화 합계에서 제외됩니다.',
    ]
    if hide_zero:
        notes.append('· 두 기간 모두 0인 회사는 제외했습니다.')
    for i, t in enumerate(notes, start=r + 2):
        ws.cell(i, 1, t).font = Font(name='맑은 고딕', size=9, color='64748B')

    for col, w in zip('ABCDEFGHI', (34, 9, 18, 18, 17, 19, 19, 18, 10)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = f'C{h2 + 1}'
    return wb


@app.route('/package-query/other-accounts')
@require_permission('package.query')
def package_query_other_accounts_page():
    """패키지 조회 › 기타계정 조회."""
    years_list = YEARS_DATA.get('years', [])
    period = (request.args.get('period') or '').strip()
    if not _valid_year(period):
        period = YEARS_DATA.get('default') or (years_list[0] if years_list else '')
    return render_template('package_query_other.html', years=years_list, period=period,
                           username=session.get('username'))


def _other_accounts_compute(period, uname):
    """others. 시트의 기타계정 상세를 계정 → 하위계정 → 회사별로 모은다 (화면 JSON·엑셀 공용).
    금액은 현지통화, 환산액은 업로드 시 사용된 환율(BS=기말, PL=평균) 적용."""
    files =[f for f in _latest_files_by_company(period, uname).values() if f.get('path')]
    workers = min(8, max(1, len(files)))
    with ThreadPoolExecutor(max_workers=workers) as ex:
        parsed = list(ex.map(lambda f: read_other_accounts(f['path']), files))

    master_rank = {_norm_company_name(c.get('name')): i
                   for i, c in enumerate(_load_company_master().get('companies') or [])}
    accounts = {}       # code → 집계
    order = []          # 시트상 계정 순서
    no_sheet, errors = [], []
    for f, res in zip(files, parsed):
        company = f.get('company')
        ex_ = f.get('extracted') or {}
        currency = ex_.get('currency') or 'KRW'
        sheets = ex_.get('sheets') or {}
        if res.get('error'):
            errors.append({'company': company, 'message': res['error']})
            continue
        if not res.get('sheet_found'):
            no_sheet.append(company)
            continue
        for acc in res['accounts']:
            code = acc['code']
            is_bs = code[:1] in ('1', '2', '3')
            if currency == 'KRW':
                rate = 1.0
            else:
                rate = float((ex_.get('fx_spot_current') if is_bs else ex_.get('fx_avg')) or 1.0)
            if code not in accounts:
                fs_acc = (sheets.get('BS' if is_bs else 'PL_MF') or {}).get(code) or {}
                accounts[code] = {'code': code, 'name': acc['name'], 'kor': fs_acc.get('kor') or '',
                                  'sheet': 'BS' if is_bs else 'PL_MF', 'subs': {}, 'diffs': []}
                order.append(code)
            a = accounts[code]
            if not a['kor']:
                a['kor'] = ((sheets.get(a['sheet']) or {}).get(code) or {}).get('kor') or ''
            for r in acc['rows']:
                sub = a['subs'].setdefault(r['sub'] or '', [])
                sub.append({'company': company, 'currency': currency, 'rate': rate,
                            'local': r['amount'], 'krw': round(r['amount'] * rate),
                            'desc': r['desc'], '_rank': master_rank.get(_norm_company_name(company), 10**6)})
            if abs(acc.get('diff') or 0) >= 1:
                a['diffs'].append({'company': company, 'currency': currency,
                                   'total': acc['total'], 'fs': acc['fs'], 'diff': acc['diff'],
                                   'diff_krw': round(acc['diff'] * rate)})

    out_accounts = []
    for code in order:
        a = accounts[code]
        subs = []
        for name, rows in a['subs'].items():
            rows.sort(key=lambda x: (-abs(x['krw']), x.pop('_rank'), x['company']))
            subs.append({'sub': name, 'krw': sum(x['krw'] for x in rows),
                         'companies': len({x['company'] for x in rows}), 'rows': rows})
        subs.sort(key=lambda s: -abs(s['krw']))
        out_accounts.append({
            'code': code, 'name': a['name'], 'kor': a['kor'], 'sheet': a['sheet'],
            'sheet_label': dict(_PQ_SHEETS).get(a['sheet'], ''),
            'krw': sum(s['krw'] for s in subs),
            'companies': len({x['company'] for s in subs for x in s['rows']}),
            'subs': subs, 'diffs': a['diffs'],
        })
    return {
        'period': period, 'scanned': len(files),
        'accounts': out_accounts,
        'no_sheet': sorted(no_sheet), 'errors': errors,
    }


@app.route('/package-query/other-accounts/data')
@require_permission('package.query')
def package_query_other_accounts_data():
    period = (request.args.get('period') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    return jsonify(_other_accounts_compute(period, session.get('username')))


@app.route('/package-query/other-accounts/excel')
@require_permission('package.query')
def package_query_other_accounts_excel():
    """기타계정 조회 결과 엑셀. 화면 필터(code·q·hide_zero)를 그대로 적용한다."""
    period = (request.args.get('period') or '').strip()
    if not _valid_year(period):
        return '유효한 결산기간을 선택해주세요.', 400
    result = _other_accounts_compute(period, session.get('username'))
    wb = _other_accounts_workbook(
        result,
        code=(request.args.get('code') or '').strip(),
        q=(request.args.get('q') or '').strip(),
        hide_zero=request.args.get('hide_zero') == '1',
    )
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=f'기타계정조회_{period}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


def _other_accounts_workbook(result, code='', q='', hide_zero=True):
    """기타계정 엑셀 — 요약 / 상세(계정›하위계정›회사, 소계 수식) / 데이터(한 줄 목록, 필터용)
    / 대사차이(있을 때)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    period = result['period']
    ql = q.lower()

    def _match(row, sub):
        return not ql or any(ql in str(s or '').lower() for s in (row['company'], sub, row['desc']))

    # 화면과 같은 필터 적용
    accounts = []
    for a in result['accounts']:
        if code and a['code'] != code:
            continue
        subs = []
        for s in a['subs']:
            rows = [r for r in s['rows'] if (not hide_zero or abs(r['local']) > 1e-9) and _match(r, s['sub'])]
            if rows:
                subs.append({**s, 'rows': rows})
        if q and not subs:
            continue
        accounts.append({**a, 'subs': subs})

    font = Font(name='맑은 고딕', size=10)
    bold = Font(name='맑은 고딕', size=10, bold=True)
    hdr_font = Font(name='맑은 고딕', size=10, bold=True, color='1F3864')
    note_font = Font(name='맑은 고딕', size=9, color='64748B')
    title_font = Font(name='맑은 고딕', size=14, bold=True, color='1F3864')
    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')
    wrap = Alignment(vertical='top', wrap_text=True)
    fill_hdr = PatternFill('solid', start_color='EEF2F7')
    fill_acc = PatternFill('solid', start_color='DCE6F7')
    fill_sub = PatternFill('solid', start_color='F2F6FC')
    FMT_LOCAL = '#,##0.00;[Red]-#,##0.00;0'
    FMT_KRW = '#,##0;[Red]-#,##0;0'

    cond = [f'결산기간 {period}', f'패키지 {result["scanned"]}개']
    if code:
        cond.append(f'계정 {code}')
    if q:
        cond.append(f'검색 "{q}"')
    if hide_zero:
        cond.append('금액 0인 행 제외')
    cond_text = ' · '.join(cond)

    def _header(ws, row, heads):
        for ci, h in enumerate(heads, 1):
            c = ws.cell(row, ci, h)
            c.font, c.fill, c.border, c.alignment = hdr_font, fill_hdr, border, center

    def _style(ws, row, ncol, f=font, fill=None):
        for ci in range(1, ncol + 1):
            c = ws.cell(row, ci)
            c.font, c.border = f, border
            if fill:
                c.fill = fill

    wb = Workbook()

    # ── 상세: 계정 › 하위계정(소계 수식) › 회사 ─────────────────────
    det = wb.active
    det.title = '상세'
    det['A1'] = '기타계정 조회 — 상세'
    det['A1'].font = title_font
    det['A2'] = cond_text
    det['A2'].font = font
    heads = ['계정 / 하위계정 / 회사', '통화', '현지금액', '원화 환산액', '설명']
    _header(det, 4, heads)
    r = 5
    acc_total_row = {}        # 계정코드 → 상세 시트의 계정 행 (요약에서 합계 참조·링크)
    for a in accounts:
        if not a['subs']:
            continue
        acc_row = r
        det.cell(r, 1, f"{a['code']}  {a['kor'] or a['name']}  ({a['sheet_label']})")
        _style(det, r, 5, bold, fill_acc)
        r += 1
        sub_rows = []
        for s in a['subs']:
            sub_row = r
            sub_rows.append(sub_row)
            det.cell(r, 1, s['sub'] or '(하위계정 미선택)')
            det.cell(r, 5, f"{len(s['rows'])}건 · {len({x['company'] for x in s['rows']})}개사")
            _style(det, r, 5, bold, fill_sub)
            r += 1
            for x in s['rows']:
                det.cell(r, 1, '    ' + x['company'])
                det.cell(r, 2, x['currency']).alignment = center
                det.cell(r, 3, x['local']).number_format = FMT_LOCAL
                det.cell(r, 4, x['krw']).number_format = FMT_KRW
                det.cell(r, 5, x['desc'])
                _style(det, r, 5)
                det.cell(r, 5).alignment = wrap
                r += 1
            det.cell(sub_row, 4, f'=SUM(D{sub_row + 1}:D{r - 1})').number_format = FMT_KRW
        det.cell(acc_row, 4, '=' + '+'.join(f'D{x}' for x in sub_rows)).number_format = FMT_KRW
        acc_total_row[a['code']] = acc_row
    if not acc_total_row:
        det.cell(r, 1, '조건에 맞는 입력이 없습니다.').font = note_font
    for col, w in zip('ABCDE', (52, 9, 20, 20, 60)):
        det.column_dimensions[col].width = w
    det.freeze_panes = 'A5'

    # ── 요약: 계정별 합계 (상세 시트 합계 참조) ────────────────────
    summ = wb.create_sheet('요약', 0)
    summ['A1'] = '기타계정 조회 — 요약'
    summ['A1'].font = title_font
    summ['A2'] = cond_text
    summ['A2'].font = font
    _header(summ, 4, ['계정코드', '계정명', '영문명', '구분', '입력 회사 수', '하위계정 수', '원화 합계', '대사 차이'])
    r = 5
    link_font = Font(name='맑은 고딕', size=10, color='0563C1', underline='single')
    for a in accounts:
        summ.cell(r, 1, a['code']).alignment = center
        summ.cell(r, 2, a['kor'] or a['name'])
        summ.cell(r, 3, a['name'])
        summ.cell(r, 4, a['sheet_label']).alignment = center
        summ.cell(r, 5, len({x['company'] for s in a['subs'] for x in s['rows']}))
        summ.cell(r, 6, len(a['subs']))
        if a['code'] in acc_total_row:
            row_no = acc_total_row[a['code']]
            summ.cell(r, 7, f"='상세'!D{row_no}")
            summ.cell(r, 2).hyperlink = f"#'상세'!A{row_no}"
        else:
            summ.cell(r, 7, 0)
        summ.cell(r, 7).number_format = FMT_KRW
        summ.cell(r, 8, f"{len(a['diffs'])}개사" if a['diffs'] else '')
        _style(summ, r, 8)
        if a['code'] in acc_total_row:
            summ.cell(r, 2).font = link_font     # 클릭하면 상세 시트의 해당 계정으로 이동
        if a['diffs']:
            summ.cell(r, 8).font = Font(name='맑은 고딕', size=10, bold=True, color='9A3412')
        r += 1
    note_row = r + 1
    summ.cell(note_row, 1, '· 원화 합계는 재무상태표·손익계산서 계정이 섞여 있어 계정 간 합산하지 않습니다.').font = note_font
    summ.cell(note_row + 1, 1, '· 현지금액은 others. 시트 입력값(K-GAAP 조정 후 현지통화), 원화 환산액은 업로드 시 환율'
                               '(재무상태표=기말환율, 손익계산서=평균환율) 적용 값입니다.').font = note_font
    if result['no_sheet']:
        summ.cell(note_row + 2, 1, '· others 시트 없음: ' + ', '.join(result['no_sheet'])).font = note_font
    if result['errors']:
        summ.cell(note_row + 3, 1, '· 읽기 오류: ' + ', '.join(
            f"{e['company']}({e['message']})" for e in result['errors'])).font = note_font
    for col, w in zip('ABCDEFGH', (11, 24, 40, 12, 12, 12, 20, 11)):
        summ.column_dimensions[col].width = w
    summ.freeze_panes = 'A5'

    # ── 데이터: 한 줄 목록 (피벗·필터용) ──────────────────────────
    flat = wb.create_sheet('데이터')
    flat_heads = ['계정코드', '계정명', '구분', '하위계정', '회사', '통화', '현지금액', '적용환율', '원화 환산액', '설명']
    _header(flat, 1, flat_heads)
    r = 2
    for a in accounts:
        for s in a['subs']:
            for x in s['rows']:
                vals = [a['code'], a['kor'] or a['name'], a['sheet_label'], s['sub'] or '(하위계정 미선택)',
                        x['company'], x['currency'], x['local'], x['rate'], x['krw'], x['desc']]
                for ci, v in enumerate(vals, 1):
                    flat.cell(r, ci, v)
                _style(flat, r, len(flat_heads))
                flat.cell(r, 7).number_format = FMT_LOCAL
                flat.cell(r, 8).number_format = '#,##0.0000'
                flat.cell(r, 9).number_format = FMT_KRW
                r += 1
    if r > 2:
        flat.auto_filter.ref = f'A1:J{r - 1}'
    for col, w in zip('ABCDEFGHIJ', (11, 20, 11, 40, 34, 7, 18, 11, 18, 60)):
        flat.column_dimensions[col].width = w
    flat.freeze_panes = 'A2'

    # ── 대사차이: others 시트 Total ≠ 재무제표 ────────────────────
    diffs = [(a, d) for a in accounts for d in a['diffs']]
    if diffs:
        dws = wb.create_sheet('대사차이')
        _header(dws, 1, ['계정코드', '계정명', '회사', '통화', 'others Total', '재무제표(FS)', '차이(현지)', '차이(원화)'])
        for i, (a, d) in enumerate(diffs, 2):
            vals = [a['code'], a['kor'] or a['name'], d['company'], d['currency'],
                    d['total'], d['fs'], d['diff'], d['diff_krw']]
            for ci, v in enumerate(vals, 1):
                dws.cell(i, ci, v)
            _style(dws, i, 8)
            for ci in (5, 6, 7):
                dws.cell(i, ci).number_format = FMT_LOCAL
            dws.cell(i, 8).number_format = FMT_KRW
        for col, w in zip('ABCDEFGH', (11, 20, 34, 7, 18, 18, 16, 16)):
            dws.column_dimensions[col].width = w
        dws.freeze_panes = 'A2'

    return wb


# ─── 패키지 검증 ────────────────────────────────────────────────────────────

@app.route('/admin/package-verify')
@require_permission('package.verify')
def admin_package_verify_page():
    """패키지 검증 페이지 (HTML). 향후 다양한 검증 항목 카드 형태로 확장."""
    years_list = YEARS_DATA.get('years', [])
    year = (request.args.get('year') or '').strip()
    if not year or not _valid_year(year):
        year = YEARS_DATA.get('default') or (years_list[0] if years_list else '')
    return render_template(
        'package_verify.html',
        year=year,
        years=years_list,
        username=session.get('username'),
    )


@app.route('/admin/package-verify/wcf-diff')
@require_permission('package.verify')
def admin_package_verify_wcf_diff():
    """WCF 시트 Diff(N열) 검증 결과 JSON.

    Diff != 0 인 행이 있는 회사 + WCF 시트 누락/오류 회사만 반환.
    Diff가 모두 0인 회사는 결과에서 제외 (정상).
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    # 같은 회사 다중 업로드는 최신 1개만
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    # 병렬 검증 — I/O 바운드(openpyxl zip 압축해제)라 ThreadPool로 효과적
    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_wcf_diff(path)
        dt = _time.time() - t0
        print(f'[패키지 검증] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'], 'rows': [],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'WCF 시트 없음', 'rows': [],
            }
        rows = ver.get('rows') or []
        if not rows:
            return None   # 정상: 결과에서 제외
        rows_missing_reason = sum(1 for r in rows if not (r.get('o') or '').strip())
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'diff' if rows_missing_reason == 0 else 'diff_no_reason',
            'rows_count': len(rows),
            'rows_missing_reason': rows_missing_reason,
            'rows': rows,
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)

    # max_workers: 파일 수와 8 중 작은 값. 너무 크면 디스크 I/O 경합
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증] WCF Diff 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    # 정렬: error → no_sheet → diff_no_reason → diff → 회사명순
    status_rank = {'error': 0, 'no_sheet': 1, 'diff_no_reason': 2, 'diff': 3}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
    })


@app.route('/admin/package-verify/wcf-accounts')
@require_permission('package.verify')
def admin_package_verify_wcf_accounts():
    """WCF 시트 J/M 계정 입력 오류 검증 결과 JSON.

    J(=Adjustment expense)에 수익코드(41/44/46) 또는
    M(=Adjustment revenue)에 비용코드(42/43/45/48, 5xxx) 가
    잘못 입력된 행을 회사별로 집계.
    오류 행이 없는 회사는 결과에서 제외 (WCF 시트 누락/오류 회사는 포함).
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_wcf_accounts(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/계정] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'], 'rows': [],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'WCF 시트 없음', 'rows': [],
            }
        rows = ver.get('rows') or []
        if not rows:
            return None
        j_wrong = sum(1 for r in rows if r.get('side') == 'J')
        m_wrong = sum(1 for r in rows if r.get('side') == 'M')
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'account_misplaced',
            'rows_count': len(rows),
            'j_wrong': j_wrong,    # J(비용)에 수익코드
            'm_wrong': m_wrong,    # M(수익)에 비용코드
            'rows': rows,
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/계정] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/계정] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'account_misplaced': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
    })


@app.route('/admin/package-verify/wcf-signs')
@require_permission('package.verify')
def admin_package_verify_wcf_signs():
    """WCF U/X/AB/AE 컬럼의 CF 코드별 합계 음수 검증 결과 JSON.

    각 컬럼은 양수만 들어가야 하는 Cash-in/out 금액 컬럼이므로,
    동일 CF 코드 합계가 음수이면 부호 오입력으로 판정.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_wcf_signs(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/부호] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'], 'items': [],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'WCF 시트 없음', 'items': [],
            }
        items = ver.get('items') or []
        if not items:
            return None
        # 컬럼별 카운트
        by_col = {}
        for it in items:
            by_col[it['column']] = by_col.get(it['column'], 0) + 1
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'sign_negative',
            'items_count': len(items),
            'by_column': by_col,
            'items': items,
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/부호] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/부호] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'sign_negative': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
    })


@app.route('/admin/package-verify/wcf-severance')
@require_permission('package.verify')
def admin_package_verify_wcf_severance():
    """WCF P열 CF2200401(퇴직금의 지급)의 R열 합계가 양수인 회사 검증.

    해당 항목은 Cash-out 성격이라 음수가 정상.
    합계가 0 보다 크면 부호 오입력으로 판정.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_wcf_code_positive(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/퇴직금] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'], 'rows': [],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'WCF 시트 없음', 'rows': [],
            }
        if not ver.get('is_positive'):
            return None   # 정상(음수 or 0 or 코드 없음)
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'sign_positive',
            'target_code': ver.get('target_code'),
            'name': ver.get('name') or '',
            'sum': ver.get('sum'),
            'rows': ver.get('rows') or [],
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/퇴직금] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/퇴직금] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'sign_positive': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
        'target_code': 'CF2200401',
        'target_name': '퇴직금의 지급',
    })


@app.route('/admin/package-verify/cf3-liquidity')
@require_permission('package.verify')
def admin_package_verify_cf3_liquidity():
    """CF3 유동성장기차입금(2100201) 블록의 '신규차입' Total 금액이
    0이 아닌 회사 검증.

    유동성장기차입금은 장기차입금의 유동성대체분이라 신규차입이 잡히면 이상치.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_cf3_current_portion_new_borrowing(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/유동성차입] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'CF3 시트 없음',
            }
        if not ver.get('is_flagged'):
            return None   # 정상(신규차입 0 or 블록/행 없음)
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'new_borrow_positive',
            'row': ver.get('row'),
            'new_borrow': ver.get('new_borrow'),
            'affiliates': ver.get('affiliates'),
            'third_party': ver.get('third_party'),
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/유동성차입] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/유동성차입] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'new_borrow_positive': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
        'target_code': '2100201',
        'target_name': '유동성장기차입금 / 신규차입',
    })


@app.route('/admin/package-verify/cf-other-transfer')
@require_permission('package.verify')
def admin_package_verify_cf_other_transfer():
    """CF1/CF2/CF3 "2. 기타증감 내용" 섹션에 기재된 내용이 있는 회사 검증.

    세 시트 중 하나라도 기타증감 입력행이 있으면 표시.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_cf_other_transfer(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/기타증감] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'CF1/CF2/CF3 시트 없음',
            }
        if not ver.get('is_flagged'):
            return None   # 정상(기타증감 내용 없음)
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'has_other_transfer',
            'by_sheet': ver.get('by_sheet') or {},
            'sheets_with_content': ver.get('sheets_with_content') or [],
            'entries_count': ver.get('entries_count') or 0,
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/기타증감] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/기타증감] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'has_other_transfer': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
        'target_name': 'CF1/CF2/CF3 기타증감 내용',
    })


@app.route('/admin/package-verify/cf4-other-transfer')
@require_permission('package.verify')
def admin_package_verify_cf4_other_transfer():
    """CF4 "6. 기타변동 내용" 섹션에 기재된 내용이 있는 회사 검증 (유형자산)."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_cf4_other_transfer(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/CF4 기타변동] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'CF4 시트 없음',
            }
        if not ver.get('is_flagged'):
            return None   # 정상(기타변동 내용 없음)
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'has_cf4_transfer',
            'entries': ver.get('entries') or [],
            'entries_count': ver.get('entries_count') or 0,
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/CF4 기타변동] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/CF4 기타변동] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'has_cf4_transfer': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
        'target_name': 'CF4 기타변동 내용 (유형자산)',
    })


@app.route('/admin/package-verify/cf41-other-transfer')
@require_permission('package.verify')
def admin_package_verify_cf41_other_transfer():
    """CF4-1 "3. 기타변동 내용" 섹션에 기재된 내용이 있는 회사 검증 (무형자산)."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_cf41_other_transfer(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/CF4-1 기타변동] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'error', 'message': ver['error'],
            }
        if not ver.get('sheet_found'):
            return {
                'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'no_sheet', 'message': 'CF4-1 시트 없음',
            }
        if not ver.get('is_flagged'):
            return None   # 정상(기타변동 내용 없음)
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'has_cf4_transfer',
            'entries': ver.get('entries') or [],
            'entries_count': ver.get('entries_count') or 0,
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/CF4-1 기타변동] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/CF4-1 기타변동] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'has_cf4_transfer': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
        'target_name': 'CF4-1 기타변동 내용 (무형자산)',
    })


@app.route('/admin/package-verify/gaap-retained-earnings')
@require_permission('package.verify')
def admin_package_verify_gaap_re():
    """GAAP 미처분이익잉여금 롤포워드(하드) + 보험수리적손익 변동(검토) 검증.
    PY 시트 GAAP Diff 표(M=코드, N=전기, O=당기) 기준."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _verify_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        currency = (f.get('extracted') or {}).get('currency')
        ver = verify_gaap_retained_earnings(path)
        if ver.get('error'):
            return {'company': company, 'currency': currency, 'file_id': f.get('id'),
                    'status': 'error', 'message': ver['error']}
        if not ver.get('sheet_found'):
            return {'company': company, 'currency': currency, 'file_id': f.get('id'),
                    'status': 'no_sheet', 'message': 'PY 시트 없음'}
        if not ver.get('found') or not ver.get('is_flagged'):
            return None   # GAAP Diff 표 없음 또는 정상
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'gaap_re_error' if ver.get('severity') == 'error' else 'gaap_re_review',
            'cur_re': ver.get('cur_re'), 'prior_re': ver.get('prior_re'),
            'prior_ni': ver.get('prior_ni'), 'roll_diff': ver.get('roll_diff'),
            'roll_diff2': ver.get('roll_diff2'), 'roll_ok': ver.get('roll_ok'),
            'cur_oci': ver.get('cur_oci'), 'prior_oci': ver.get('prior_oci'),
            'oci_change': ver.get('oci_change'),
        }

    valid_files = [f for f in files if f.get('path') and f.get('company')]
    scanned = len(valid_files)
    workers = min(8, max(1, scanned)) if scanned else 1
    t_total = _time.time()
    print(f'[패키지 검증/GAAP 이익잉여금] 시작: {scanned}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        all_results = list(ex.map(_verify_one, valid_files))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/GAAP 이익잉여금] 완료: {_time.time()-t_total:.1f}초, 특이사항 {len(results)}개사', flush=True)

    status_rank = {'error': 0, 'no_sheet': 1, 'gaap_re_error': 2, 'gaap_re_review': 3}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': scanned,
        'with_issues': len(results),
        'companies': results,
        'target_name': 'GAAP 이익잉여금 (미처분 롤포워드 + 보험수리적손익)',
    })


@app.route('/admin/package-verify/wce-label-match')
@require_permission('package.verify')
def admin_package_verify_wce_label_match():
    """WCE 자본변동표 라벨 매칭 검증.
    패키지 자본변동표의 움직임 행 라벨이 WCE 스키마 row key(별칭 매핑 후)와 달라
    _lookup_local이 0으로 버리는(=WCE에 안 들어가는) 비0 셀이 있는 회사 표시.
    그 값은 대차 차이로 해외사업환산손익(3400104)에 잘못 흡수된다.
    분기 무관(자본변동표는 매분기 작성). 시트 재파싱 없이 추출된 wce_local_full 검사."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    def _verify_one(f):
        company = f.get('company')
        if not company:
            return None
        extracted = f.get('extracted') or {}
        currency = extracted.get('currency')
        ver = verify_wce_label_match(extracted)
        if ver.get('error'):
            return {'company': company, 'currency': currency, 'file_id': f.get('id'),
                    'status': 'error', 'message': ver['error']}
        if not ver.get('has_local'):
            return {'company': company, 'currency': currency, 'file_id': f.get('id'),
                    'status': 'no_sheet', 'message': 'WCE(자본변동표) 데이터 없음'}
        if not ver.get('is_flagged'):
            return None
        return {'company': company, 'currency': currency, 'file_id': f.get('id'),
                'status': 'wce_label_unmatched', 'orphans': ver.get('orphans')}

    # 추출된 데이터만 검사하므로(파일 I/O 없음) 병렬 불필요.
    results = [r for r in (_verify_one(f) for f in files) if r is not None]
    status_rank = {'error': 0, 'no_sheet': 1, 'wce_label_unmatched': 2}
    results.sort(key=lambda r: (status_rank.get(r.get('status'), 9), r.get('company') or ''))
    return jsonify({
        'year': year,
        'scanned': len(files),
        'with_issues': len(results),
        'companies': results,
        'target_name': 'WCE 자본변동표 라벨 매칭',
    })


@app.route('/admin/package-verify/l2-verification')
@require_permission('package.verify')
def admin_package_verify_l2_verification():
    """L2 시트 verification 테이블 — G='Y' 회사 + H 사유 표시.

    각 회사의 L2 시트에 있는 'Verification' 라벨 아래 표에서
    G열(오류 Alert)이 'Y'인 행을 찾는다. Y가 있으면 H열(사유 Reason)을 표시.
    H가 비어있는 경우 'reason_missing' 플래그로 강조.

    주석검증이므로 4분기(4Q)에만 실행 가능.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if not year.endswith('-4Q'):
        return jsonify({
            'error': '주석 검증은 4분기(4Q)에만 가능합니다. '
                     '결산기간을 4분기로 선택해주세요.',
            'reason': 'quarter_restricted',
        }), 400

    files = _collect_files_for_year(year)
    import time as _time

    def _verify_one(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        currency = (f.get('extracted') or {}).get('currency')
        t0 = _time.time()
        ver = extract_l2_verification(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/L2] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)
        if ver.get('error') and not ver.get('sheet_found'):
            return {'company': company, 'currency': currency, 'file_id': f.get('id'),
                    'status': 'error', 'message': ver['error'], 'y_rows': []}
        if not ver.get('sheet_found'):
            return {'company': company, 'currency': currency, 'file_id': f.get('id'),
                    'status': 'no_sheet', 'message': 'L2 시트 없음', 'y_rows': []}
        y_rows = ver.get('y_rows') or []
        if not y_rows:
            return None   # G='Y' 없으면 정상 → 결과 제외
        # 사유 미입력 분리
        has_missing = any(not r.get('reason') for r in y_rows)
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'reason_missing' if has_missing else 'has_alert',
            'verify_row': ver.get('verify_row'),
            'y_rows': y_rows,
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[패키지 검증/L2] 시작: {len(valid)}개 패키지, 워커 {workers}개',
          flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        all_results = list(exr.map(_verify_one, valid))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/L2] 완료: {_time.time()-t_total:.1f}초,'
          f' 특이사항 {len(results)}개사', flush=True)

    # 정렬: error / no_sheet / reason_missing / has_alert / 회사명
    rank = {'error': 0, 'no_sheet': 1, 'reason_missing': 2, 'has_alert': 3}
    results.sort(key=lambda r: (rank.get(r.get('status'), 9),
                                r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': len(valid),
        'with_issues': len(results),
        'companies': results,
    })


@app.route('/admin/package-verify/retirement-benefit')
@require_permission('package.verify')
def admin_package_verify_retirement_benefit():
    """L3/L3-1 시트의 입력값이 회계기준(Cover!B27)과 맞지 않는 회사 표시.

    IFRS(K-IFRS) 회사는 L3-1을 사용해야 하므로 L3에 입력값이 있으면 오입력.
    K-GAAP 회사는 L3을 사용해야 하므로 L3-1에 입력값이 있으면 오입력.

    주석검증이므로 4분기(4Q)에만 실행 가능.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if not year.endswith('-4Q'):
        return jsonify({
            'error': '주석 검증은 4분기(4Q)에만 가능합니다. '
                     '결산기간을 4분기로 선택해주세요.',
            'reason': 'quarter_restricted',
        }), 400

    files = _collect_files_for_year(year)
    import time as _time

    def _verify_one(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        currency = (f.get('extracted') or {}).get('currency')
        t0 = _time.time()
        ver = verify_retirement_benefit(path)
        dt = _time.time() - t0
        print(f'[패키지 검증/퇴직급여] {company} - {dt:.1f}초'
              + (f' (ERROR: {ver.get("error")})' if ver.get('error') else ''),
              flush=True)

        if ver.get('error'):
            return {'company': company, 'currency': currency,
                    'file_id': f.get('id'),
                    'status': 'error', 'message': ver['error'],
                    'rows': []}
        if not ver.get('cover_found'):
            return {'company': company, 'currency': currency,
                    'file_id': f.get('id'),
                    'status': 'no_sheet', 'message': 'Cover 시트 없음',
                    'rows': []}
        if ver.get('standard') is None:
            return {'company': company, 'currency': currency,
                    'file_id': f.get('id'),
                    'status': 'unknown_standard',
                    'message': f'회계기준 판별 불가 (Cover!B27='
                               f'{ver.get("standard_raw") or "(빈 값)"})',
                    'standard_raw': ver.get('standard_raw'),
                    'rows': []}
        if not ver.get('is_misplaced'):
            return None   # 정상
        return {
            'company': company, 'currency': currency, 'file_id': f.get('id'),
            'status': 'misplaced',
            'standard': ver.get('standard'),
            'standard_raw': ver.get('standard_raw'),
            'target_sheet': ver.get('target_sheet'),
            'rows': ver.get('rows') or [],
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[패키지 검증/퇴직급여] 시작: {len(valid)}개 패키지, '
          f'워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        all_results = list(exr.map(_verify_one, valid))
    results = [r for r in all_results if r is not None]
    print(f'[패키지 검증/퇴직급여] 완료: {_time.time()-t_total:.1f}초, '
          f'특이사항 {len(results)}개사', flush=True)

    rank = {'error': 0, 'no_sheet': 1, 'unknown_standard': 2, 'misplaced': 3}
    results.sort(key=lambda r: (rank.get(r.get('status'), 9),
                                r.get('company') or ''))

    return jsonify({
        'year': year,
        'scanned': len(valid),
        'with_issues': len(results),
        'companies': results,
    })


# ─── 주석 합산 ───────────────────────────────────────────────────────────────

@app.route('/admin/note-aggregate')
@require_permission('note.aggregate')
def admin_note_aggregate_page():
    """주석 합산 페이지 (HTML). 주석은 4분기에만 해당."""
    years_list = YEARS_DATA.get('years', [])
    year = (request.args.get('year') or '').strip()
    if not year or not _valid_year(year):
        # 4Q 우선 선택 (주석은 4분기에만)
        q4 = [y for y in years_list if y.endswith('-4Q')]
        year = q4[0] if q4 else (YEARS_DATA.get('default') or
                                 (years_list[0] if years_list else ''))
    # 4Q만 노출 (주석 비대상 분기는 드롭다운에서 제외)
    q4_years = [y for y in years_list if y.endswith('-4Q')]
    return render_template(
        'note_aggregate.html',
        year=year,
        years=q4_years or years_list,
        username=session.get('username'),
    )


@app.route('/admin/note-aggregate/l1-borrowings')
@require_permission('note.aggregate')
def admin_note_aggregate_l1():
    """L1 단기차입금 종류별 회사 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    # 중앙 환율(2025-4Q current) 우선
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l1_borrowings(path)
        dt = _time.time() - t0
        print(f'[주석합산 L1] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company, 'currency': currency, 'spot': spot,
            'file_id': f.get('id'),
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'categories': result.get('categories') or [],
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 L1] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 L1] 완료: {_time.time()-t_total:.1f}초', flush=True)

    # 종류(key)별로 재배열
    cats = {}
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        spot = co.get('spot') or 0
        for cat in co['categories']:
            k = cat['key']
            if k not in cats:
                cats[k] = {'key': k, 'name': cat['name'], 'code': cat['code'], 'rows': []}
            for row in cat['rows']:
                local = row['amount'] or 0
                krw = (local * spot) if spot else 0
                cats[k]['rows'].append({
                    'company': co['company'],
                    'currency': co['currency'],
                    'spot': spot,
                    'creditor_type': row['creditor_type'],
                    'creditor': row['creditor'],
                    'rate': row['rate'],
                    'local': local,
                    'krw': krw,
                })

    # key 숫자순 정렬
    categories_out = []
    for k in sorted(cats.keys(), key=lambda x: int(x) if str(x).isdigit() else 999):
        c = cats[k]
        # 카테고리 내 회사명순 정렬
        c['rows'].sort(key=lambda r: (r['company'] or '', r['creditor'] or ''))
        total_krw = sum(r['krw'] for r in c['rows'])
        by_cur = {}
        for r in c['rows']:
            by_cur[r['currency']] = by_cur.get(r['currency'], 0) + r['local']
        categories_out.append({
            'key': c['key'], 'name': c['name'], 'code': c['code'],
            'rows': c['rows'],
            'total_krw': total_krw,
            'total_local_by_currency': by_cur,
        })

    grand_total_krw = sum(c['total_krw'] for c in categories_out)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'categories': categories_out,
        'grand_total_krw': grand_total_krw,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L1 시트 없음',
        } for r in errors],
    }

    # 엑셀 산출물 생성 (results/note_aggregate/ 하위)
    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L1_단기차입금_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l1_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 L1] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l4-loan-facility')
@require_permission('note.aggregate')
def admin_note_aggregate_l4():
    """L4 대출한도 약정(1-1) 회사 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l4_loan_facility(path)
        dt = _time.time() - t0
        print(f'[주석합산 L4] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company, 'currency': currency, 'spot': spot,
            'file_id': f.get('id'),
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'section_label': result.get('section_label'),
            'rows': result.get('rows') or [],
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 L4] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 L4] 완료: {_time.time()-t_total:.1f}초', flush=True)

    # 행 단위로 평탄화 (회사명 + KRW 환산)
    rows_out = []
    by_cur = {}
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        spot = co.get('spot') or 0
        # 회사의 패키지 통화: 명세 라인에 통화가 따로 적혀 있으면 그 통화로
        # 환산하기 위해 라인별 currency 사용 (KRW 라인은 spot=1.0 처리)
        for row in co['rows']:
            line_cur = (row.get('currency') or 'KRW').strip().upper() or 'KRW'
            if line_cur == 'KRW':
                line_spot = 1.0
            else:
                # 라인 통화가 패키지 통화와 같으면 패키지 spot 사용
                if line_cur == co.get('currency'):
                    line_spot = spot
                else:
                    # 다른 통화면 중앙환율에서 조회 (없으면 0)
                    line_spot = (central_current.get(line_cur) or {}).get('spot') or 0
            local = row.get('amount') or 0
            krw = (local * line_spot) if line_spot else 0
            rows_out.append({
                'company':     co['company'],
                'type':        row.get('type') or '',
                'institution': row.get('institution') or '',
                'currency':    line_cur,
                'local':       local,
                'spot':        line_spot,
                'krw':         krw,
            })
            t = by_cur.setdefault(line_cur, {'local': 0.0, 'krw': 0.0})
            t['local'] += local
            t['krw']   += krw

    # 회사명 → 통화 → 금융기관 순 정렬
    rows_out.sort(key=lambda r: (r['company'] or '', r['currency'] or '',
                                 r['institution'] or '', r['type'] or ''))
    grand_total_krw = sum(r['krw'] for r in rows_out)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    with_rows = sum(1 for co in per_company if (co.get('rows') or []))

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'with_rows': with_rows,
        'rows': rows_out,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }

    # 엑셀 산출물
    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L4_대출한도약정_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l4_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 L4] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l4-lc')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_lc():
    """L4 2/2-1 (수입신용장 + 미확정 지급보증) 회사별 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        pkg_currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        pkg_spot = (central_current.get(pkg_currency) or {}).get('spot') \
                   or ex.get('fx_spot_current') or (1.0 if pkg_currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l4_lc(path)
        dt = _time.time() - t0
        print(f'[주석합산 L4-LC] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company,
            'pkg_currency': pkg_currency, 'pkg_spot': pkg_spot,
            'file_id': f.get('id'),
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'lc_open': result.get('lc_open'),
            'amount': result.get('amount'),
            'currency': result.get('currency'),
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 L4-LC] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 L4-LC] 완료: {_time.time()-t_total:.1f}초', flush=True)

    # 회사별 1행 생성
    rows_out = []
    by_cur = {}
    yes_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        if (co.get('lc_open') or '').upper() == 'YES':
            yes_count += 1
        amount = co.get('amount')
        # 통화 결정: 셀에 통화가 있으면 그것, 없으면 패키지 통화
        cur = (co.get('currency') or co.get('pkg_currency') or 'KRW').strip().upper() or 'KRW'
        # spot 결정
        if amount is None:
            spot = None
            krw = None
        else:
            if cur == 'KRW':
                spot = 1.0
            elif cur == co.get('pkg_currency'):
                spot = co.get('pkg_spot')
            else:
                spot = (central_current.get(cur) or {}).get('spot')
            krw = (amount * spot) if (spot is not None) else None

        rows_out.append({
            'company':  co['company'],
            'lc_open':  co.get('lc_open') or '',
            'amount':   amount,
            'currency': cur if amount is not None else '',
            'spot':     spot,
            'krw':      krw,
        })
        if amount is not None and krw is not None:
            t = by_cur.setdefault(cur, {'local': 0.0, 'krw': 0.0})
            t['local'] += amount
            t['krw']   += krw

    rows_out.sort(key=lambda r: (r['company'] or ''))
    grand_total_krw = sum(r['krw'] for r in rows_out if r.get('krw') is not None)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'yes_count': yes_count,
        'rows': rows_out,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L4_수입신용장_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l4lc_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 L4-LC] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l4-export')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_export():
    """L4 3/3-1 (수출채권 할인 여부 + 만기 미도래 할인금액) 회사별 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        pkg_currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        pkg_spot = (central_current.get(pkg_currency) or {}).get('spot') \
                   or ex.get('fx_spot_current') or (1.0 if pkg_currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l4_export(path)
        dt = _time.time() - t0
        print(f'[주석합산 L4-EXPORT] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company,
            'pkg_currency': pkg_currency, 'pkg_spot': pkg_spot,
            'file_id': f.get('id'),
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'discount_done': result.get('discount_done'),
            'amount': result.get('amount'),
            'currency': result.get('currency'),
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 L4-EXPORT] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 L4-EXPORT] 완료: {_time.time()-t_total:.1f}초', flush=True)

    rows_out = []
    by_cur = {}
    yes_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        if (co.get('discount_done') or '').upper() == 'YES':
            yes_count += 1
        amount = co.get('amount')
        cur = (co.get('currency') or co.get('pkg_currency') or 'KRW').strip().upper() or 'KRW'
        if amount is None:
            spot = None
            krw = None
        else:
            if cur == 'KRW':
                spot = 1.0
            elif cur == co.get('pkg_currency'):
                spot = co.get('pkg_spot')
            else:
                spot = (central_current.get(cur) or {}).get('spot')
            krw = (amount * spot) if (spot is not None) else None

        rows_out.append({
            'company':       co['company'],
            'discount_done': co.get('discount_done') or '',
            'amount':        amount,
            'currency':      cur if amount is not None else '',
            'spot':          spot,
            'krw':           krw,
        })
        if amount is not None and krw is not None:
            t = by_cur.setdefault(cur, {'local': 0.0, 'krw': 0.0})
            t['local'] += amount
            t['krw']   += krw

    rows_out.sort(key=lambda r: (r['company'] or ''))
    grand_total_krw = sum(r['krw'] for r in rows_out if r.get('krw') is not None)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'yes_count': yes_count,
        'rows': rows_out,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L4_수출채권할인_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l4_export_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 L4-EXPORT] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l4-guarantees-received')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_guarantees():
    """L4 4-1 (제공받은 보증 내용) 회사 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '', reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l4_guarantees_received(path)
        dt = _time.time() - t0
        print(f'[주석합산 L4-4-1] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company, 'currency': currency, 'spot': spot,
            'file_id': f.get('id'),
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'section_label': result.get('section_label'),
            'rows': result.get('rows') or [],
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 L4-4-1] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 L4-4-1] 완료: {_time.time()-t_total:.1f}초', flush=True)

    # 평탄화 + KRW 환산 (라인 통화 기반)
    rows_out = []
    by_cur = {}
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        for row in co['rows']:
            line_cur = (row.get('currency') or 'KRW').strip().upper() or 'KRW'
            if line_cur == 'KRW':
                line_spot = 1.0
            elif line_cur == co.get('currency'):
                line_spot = co.get('spot') or 0
            else:
                line_spot = (central_current.get(line_cur) or {}).get('spot') or 0
            local = row.get('amount') or 0
            krw = (local * line_spot) if line_spot else 0
            rows_out.append({
                'company':     co['company'],
                'guarantor':   row.get('guarantor') or '',
                'type':        row.get('type') or '',
                'currency':    line_cur,
                'local':       local,
                'spot':        line_spot,
                'krw':         krw,
                'account':     row.get('account') or '',
                'description': row.get('description') or '',
            })
            t = by_cur.setdefault(line_cur, {'local': 0.0, 'krw': 0.0})
            t['local'] += local
            t['krw']   += krw

    rows_out.sort(key=lambda r: (r['company'] or '', r['currency'] or '',
                                 r['guarantor'] or '', r['type'] or ''))
    grand_total_krw = sum(r['krw'] for r in rows_out)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    with_rows = sum(1 for co in per_company if (co.get('rows') or []))

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'with_rows': with_rows,
        'rows': rows_out,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L4_받은보증_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l4_guarantees_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 L4-4-1] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


def _aggregate_l4_table_section(year, extractor, log_tag, row_keys):
    """L4 다행 명세 섹션 공통 집계기.

    년도 파일을 수집하여 병렬로 extractor를 호출하고, 회사명·KRW 환산을
    포함한 평탄화된 행 리스트를 만들어 agg_data dict로 반환한다.

    row_keys: 데이터 행에서 보존할 키 목록 (각 추출 함수가 만드는 키 이름)
    """
    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '',
                    reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extractor(path)
        dt = _time.time() - t0
        print(f'[주석합산 {log_tag}] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company, 'currency': currency, 'spot': spot,
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'rows': result.get('rows') or [],
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 {log_tag}] 시작: {len(valid)}개 패키지, 워커 {workers}개',
          flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 {log_tag}] 완료: {_time.time()-t_total:.1f}초', flush=True)

    rows_out = []
    by_cur = {}
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        for row in co['rows']:
            line_cur = (row.get('currency') or 'KRW').strip().upper() or 'KRW'
            if line_cur == 'KRW':
                line_spot = 1.0
            elif line_cur == co.get('currency'):
                line_spot = co.get('spot') or 0
            else:
                line_spot = (central_current.get(line_cur) or {}).get('spot') or 0
            local = row.get('amount') or 0
            krw = (local * line_spot) if line_spot else 0
            out = {
                'company': co['company'],
                'currency': line_cur,
                'local': local,
                'spot': line_spot,
                'krw': krw,
            }
            for k in row_keys:
                out[k] = row.get(k, '')
            rows_out.append(out)
            t = by_cur.setdefault(line_cur, {'local': 0.0, 'krw': 0.0})
            t['local'] += local
            t['krw']   += krw

    rows_out.sort(key=lambda r: (r['company'] or '', r['currency'] or ''))
    grand_total_krw = sum(r['krw'] for r in rows_out)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    with_rows = sum(1 for co in per_company if (co.get('rows') or []))

    return {
        'year': year, 'scanned': len(per_company), 'with_rows': with_rows,
        'rows': rows_out, 'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }


# L4 8-2 보험수익금 질권설정 — 다른 회사와 같은 질권을 중복 입력하는 회사 (합계에서 제외)
L4_PLEDGE_DUP_COMPANIES = ('세아상역(개별)',)


def _l4_exclude_companies(agg, companies, reason):
    """L4 표 합산에서 회사 행을 빼 excluded_rows 로 옮기고 합계·통화별 합계를 다시 낸다."""
    keep, drop = [], []
    for r in agg.get('rows') or []:
        (drop if r.get('company') in companies else keep).append(r)
    if not drop:
        return
    by_cur = {}
    for r in keep:
        t = by_cur.setdefault(r.get('currency') or 'KRW', {'local': 0.0, 'krw': 0.0})
        t['local'] += r.get('local') or 0
        t['krw'] += r.get('krw') or 0
    agg['rows'] = keep
    agg['total_by_currency'] = by_cur
    agg['grand_total_krw'] = sum(r.get('krw') or 0 for r in keep)
    agg['excluded_rows'] = drop
    agg['excluded_reason'] = reason
    agg['excluded_total_krw'] = sum(r.get('krw') or 0 for r in drop)


def _attach_l4_excel(agg_data, year, builder, filename_prefix, log_tag):
    """build_*_excel 호출 + download_url 반환."""
    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'{filename_prefix}_{year}_{agg_data["scanned"]}개사.xlsx'
        out_path = out_dir / excel_filename
        builder(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 {log_tag}] 엑셀 생성 실패: {e}', flush=True)
    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename


@app.route('/admin/note-aggregate/l4-guarantees-provided')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_guarantees_provided():
    """L4 5-2 (제공한 보증 내용) 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_l4_table_section(
        year, extract_l4_guarantees_provided, '5-2',
        ['beneficiary', 'type', 'guaranteed_creditor', 'description'])
    _attach_l4_excel(agg, year, build_l4_guarantees_provided_excel,
                     'L4_제공한보증', '5-2')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l4-restricted-financial')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_restricted():
    """L4 7-1 (사용제한 금융상품) 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_l4_table_section(
        year, extract_l4_restricted_financial, '7-1',
        ['account', 'description'])
    _attach_l4_excel(agg, year, build_l4_restricted_excel,
                     'L4_사용제한금융상품', '7-1')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l4-insured-ppe')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_insured_ppe():
    """L4 8-1 (보험가입 유형자산) 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_l4_table_section(
        year, extract_l4_insured_ppe, '8-1',
        ['asset_type', 'insurer', 'description'])
    _attach_l4_excel(agg, year, build_l4_insured_ppe_excel,
                     'L4_보험가입유형자산', '8-1')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l4-pledged-proceeds')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_pledged_proceeds():
    """L4 8-2 (보험수익금 질권설정) 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_l4_table_section(
        year, extract_l4_pledged_proceeds, '8-2',
        ['pledgee', 'description'])
    _l4_exclude_companies(agg, L4_PLEDGE_DUP_COMPANIES,
                          '세아상역(개별) 금액은 글로벌세아와 중복되어 제외합니다.')
    _attach_l4_excel(agg, year, build_l4_pledged_proceeds_excel,
                     'L4_보험수익금질권', '8-2')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l4-pledged-assets')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_pledged_assets():
    """L4 9-1 (담보제공자산) 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_l4_table_section(
        year, extract_l4_pledged_assets, '9-1',
        ['creditor', 'asset_account', 'liability_account', 'description'])
    _attach_l4_excel(agg, year, build_l4_pledged_assets_excel,
                     'L4_담보제공자산', '9-1')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l4-lawsuits')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_lawsuits():
    """L4 6-1 (소송중인 사건) 합산 JSON. 회사 패키지 통화/spot으로 KRW 환산."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '',
                    reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l4_lawsuits(path)
        dt = _time.time() - t0
        print(f'[주석합산 6-1] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company,
            'currency': currency,
            'spot': spot,
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'rows': result.get('rows') or [],
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 6-1] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 6-1] 완료: {_time.time()-t_total:.1f}초', flush=True)

    def _as_int(v):
        try:
            return int(float(v))
        except (TypeError, ValueError):
            return 0

    def _as_float(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0

    rows_out = []
    total_count = 0
    total_claim_krw = 0.0
    total_prov_krw = 0.0
    # 원고/피고 구분 별 집계 (KRW 환산 기준)
    # (패키지 라벨: '원고(Defendant)', '피고(Plaintiff)' — 한국어 기준으로 분류)
    plaintiff_count = 0
    plaintiff_claim_krw = 0.0
    plaintiff_provision_krw = 0.0
    defendant_count = 0
    defendant_claim_krw = 0.0
    # 통화별 합계 (로컬·KRW)
    by_cur = {}

    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        cur = (co.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co['rows']:
            cnt = _as_int(row.get('count'))
            clm = _as_float(row.get('claim_amount'))
            prov = _as_float(row.get('amount'))   # F열 = provision_amount
            clm_krw = clm * spot if spot else 0
            prov_krw = prov * spot if spot else 0
            type_str = row.get('type') or ''
            rows_out.append({
                'company':              co['company'],
                'type':                 type_str,
                'count':                cnt,
                'currency':             cur,
                'spot':                 spot,
                'claim_amount':         clm,
                'provision_amount':     prov,
                'claim_amount_krw':     clm_krw,
                'provision_amount_krw': prov_krw,
            })
            total_count     += cnt
            total_claim_krw += clm_krw
            total_prov_krw  += prov_krw
            # 한국어 라벨 기준 구분
            if '피고' in type_str:
                plaintiff_count         += cnt
                plaintiff_claim_krw     += clm_krw
                plaintiff_provision_krw += prov_krw
            elif '원고' in type_str:
                defendant_count     += cnt
                defendant_claim_krw += clm_krw
            # 통화별 누적
            t = by_cur.setdefault(cur, {
                'count': 0, 'claim': 0.0, 'provision': 0.0,
                'claim_krw': 0.0, 'provision_krw': 0.0,
            })
            t['count']         += cnt
            t['claim']         += clm
            t['provision']     += prov
            t['claim_krw']     += clm_krw
            t['provision_krw'] += prov_krw

    rows_out.sort(key=lambda r: (r['company'] or '', r['type'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    with_rows = sum(1 for co in per_company if (co.get('rows') or []))

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'with_rows': with_rows,
        'rows': rows_out,
        'total_count':         total_count,
        'total_claim_krw':     total_claim_krw,
        'total_provision_krw': total_prov_krw,
        # 원고/피고 별 집계 (KRW)
        'plaintiff_count':         plaintiff_count,
        'plaintiff_claim_krw':     plaintiff_claim_krw,
        'plaintiff_provision_krw': plaintiff_provision_krw,
        'defendant_count':         defendant_count,
        'defendant_claim_krw':     defendant_claim_krw,
        # 통화별 합계
        'total_by_currency': by_cur,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L4_소송_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l4_lawsuits_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 6-1] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l4-subsequent-events')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_subsequent_events():
    """L4 10번 (보고기간일 이후 사건) — 합산 아닌 YES 회사 목록."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '',
                    reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        result = extract_l4_subsequent_events(path)
        dt = _time.time() - t0
        print(f'[주석합산 10] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company,
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'yn': result.get('yn'),
            'content': result.get('content'),
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 10] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 10] 완료: {_time.time()-t_total:.1f}초', flush=True)

    yes_rows = []
    yes_count = no_count = empty_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        yn = (co.get('yn') or '').upper()
        if yn == 'YES':
            yes_count += 1
            yes_rows.append({
                'company': co['company'],
                'yn':      'YES',
                'content': co.get('content') or '',
            })
        elif yn == 'NO':
            no_count += 1
        else:
            empty_count += 1

    yes_rows.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'yes_count': yes_count,
        'no_count': no_count,
        'empty_count': empty_count,
        'rows': yes_rows,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L4_10_보고후사건_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l4_subsequent_events_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 10] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l4-other-commitments')
@require_permission('note.aggregate')
def admin_note_aggregate_l4_other_commitments():
    """L4 11번 (그외 우발부채 및 약정사항) — 내용 있는 회사만 표시."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '',
                    reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        result = extract_l4_other_commitments(path)
        dt = _time.time() - t0
        print(f'[주석합산 11] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company,
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'content': result.get('content'),
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 11] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 11] 완료: {_time.time()-t_total:.1f}초', flush=True)

    rows_out = []
    no_content_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        content = co.get('content')
        if content:
            rows_out.append({
                'company': co['company'],
                'content': content,
            })
        else:
            no_content_count += 1

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'with_content_count': len(rows_out),
        'no_content_count': no_content_count,
        'rows': rows_out,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'L4 시트 없음',
        } for r in errors],
    }

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'L4_11_약정사항_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_l4_other_commitments_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 11] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l5-noncash')
@require_permission('note.aggregate')
def admin_note_aggregate_l5_noncash():
    """L5 1-1. 비현금거래 — 회사별 패키지 WCF 시트 G/H열(Non-cash transactions Dr./Cr.) 집계 JSON.
    환산은 평균환율 (중앙 fx[avg] → 패키지 fx_avg → KRW 1.0)."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    per_company = _a4_process_packages(year, extract_l5_noncash, 'L5-1', rate_type='avg')

    rows_out, accounts, unbalanced, errors = [], {}, [], []
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            errors.append({'company': co['company'],
                           'reason': co.get('error') or 'WCF 시트 없음'})
            continue
        items = co.get('items') or {}
        lines = items.get('rows') or []
        if not lines:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        rate = co.get('spot')
        if not rate:
            errors.append({'company': co['company'],
                           'reason': f'{cur} 평균환율 없음 — KRW 환산 제외'})
        for ln in lines:
            krw_dr = ln['dr'] * rate if rate else 0.0
            krw_cr = ln['cr'] * rate if rate else 0.0
            rows_out.append({'company': co['company'], 'currency': cur, 'rate': rate,
                             'code': ln['code'], 'account': ln['account'],
                             'local_dr': ln['dr'], 'local_cr': ln['cr'],
                             'krw_dr': krw_dr, 'krw_cr': krw_cr,
                             'krw_net': krw_dr - krw_cr})
            a = accounts.setdefault(ln['code'], {'code': ln['code'], 'account': ln['account'],
                                                 'krw_dr': 0.0, 'krw_cr': 0.0, 'companies': set()})
            if not a['account'] and ln['account']:
                a['account'] = ln['account']
            a['krw_dr'] += krw_dr
            a['krw_cr'] += krw_cr
            a['companies'].add(co['company'])
        diff = (items.get('dr_total') or 0) - (items.get('cr_total') or 0)
        if abs(diff) >= 1:
            unbalanced.append({'company': co['company'], 'currency': cur,
                               'local_dr': items.get('dr_total') or 0,
                               'local_cr': items.get('cr_total') or 0, 'diff': diff})

    acc_list = []
    for code in sorted(accounts, key=lambda c: (len(c) < 7, c)):   # 수기 '비현금거래 정리'(1·2·3) 행은 맨 뒤
        a = accounts[code]
        acc_list.append({'code': code, 'account': a['account'],
                         'krw_dr': a['krw_dr'], 'krw_cr': a['krw_cr'],
                         'krw_net': a['krw_dr'] - a['krw_cr'],
                         'company_count': len(a['companies']),
                         'companies': ', '.join(sorted(a['companies']))})
    rows_out.sort(key=lambda r: (r['company'] or '', r['code']))
    agg_data = {
        'year': year, 'scanned': len(per_company), 'with_data_count': with_data_count,
        'rate_type': 'avg',
        'accounts': acc_list, 'rows': rows_out,
        'krw_dr_total': sum(a['krw_dr'] for a in acc_list),
        'krw_cr_total': sum(a['krw_cr'] for a in acc_list),
        'unbalanced': unbalanced,
        'errors': errors,
    }
    _attach_l4_excel(agg_data, year, build_l5_noncash_excel, 'L5_1_비현금거래', 'L5-1')
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l5-ppe-payables')
@require_permission('note.aggregate')
def admin_note_aggregate_l5_ppe_payables():
    """L5 1-2. 미지급금 증감 — 회사별 패키지 WCF 시트에서 유형자산 계정(122…) 행의
    자산부채 변동 '미지급금의 증감'(CF2100102) 금액 집계 JSON. 평균환율 환산."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    per_company = _a4_process_packages(year, extract_l5_ppe_payables, 'L5-2', rate_type='avg')

    rows_out, errors, with_data = [], [], set()
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            errors.append({'company': co['company'], 'reason': co.get('error') or 'WCF 시트 없음'})
            continue
        lines = (co.get('items') or {}).get('rows') or []
        if not lines:
            continue
        with_data.add(co['company'])
        cur, rate = co.get('currency') or 'KRW', co.get('spot')
        if not rate:
            errors.append({'company': co['company'], 'reason': f'{cur} 평균환율 없음 — KRW 환산 제외'})
        for ln in lines:
            rows_out.append({'company': co['company'], 'currency': cur, 'rate': rate,
                             'code': ln['code'], 'account': ln['account'],
                             'cf_code': ln['cf_code'], 'cf_item': ln['cf_item'],
                             'local': ln['amount'], 'krw': ln['amount'] * rate if rate else 0.0})
    rows_out.sort(key=lambda r: (r['company'] or '', r['code']))
    agg_data = {
        'year': year, 'scanned': len(per_company), 'with_data_count': len(with_data),
        'rate_type': 'avg', 'rows': rows_out,
        'krw_total': sum(r['krw'] for r in rows_out),
        'errors': errors,
    }
    _attach_l4_excel(agg_data, year, build_l5_ppe_payables_excel, 'L5_2_미지급금증감', 'L5-2')
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/l6-provisions')
@require_permission('note.aggregate')
def admin_note_aggregate_l6_provisions():
    """L6 1. 충당부채 변동내역 — 연결정산표에 포함되는 회사 패키지의 WCF 시트 충당부채 행
    (유동 21007xx · 비유동 22006xx) 을 하자보수 · 공사손실 · 금융보증 · 기타로 나눠 합산.

    전기말 = C열 / 손익인식 = L(expense) − O(revenue) / 사용액 = R(자산부채 변동) / 당기말 = D열.
    환율: 전기말=전기말 spot / 손익인식·사용액=avg / 당기말=당기말 spot.
    기타 = 당기말 − (전기말 + 손익인식 + 사용액) — 원화로 역산하므로 환율차이도 기타에 들어간다.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    cache = {}

    def ext_for(cat):
        def f(path):
            r = cache.get(path)
            if r is None:
                r = cache[path] = extract_l6_provisions(path)
            c = (r.get('cats') or {}).get(cat) or {}
            return {'sheet_found': r.get('sheet_found'), 'error': r.get('error'),
                    'items': {k: c.get(k) or 0.0 for k in ('beginning', 'ending', *L6_PROV_VAR_KEYS)}
                             if c else {}}
        return f

    parts = [(cat, label, _l3_process_with_fx_effect(year, ext_for(cat), L6_PROV_VAR_KEYS,
                                                     f'L6-1 {label}', consolidated_only=True))
             for cat, label in L6_PROV_CATS]
    order = {cat: i for i, (cat, _l) in enumerate(L6_PROV_CATS)}
    rows, cat_totals = [], []
    total = dict.fromkeys(L6_PROV_KEYS, 0.0)
    for cat, label, a in parts:
        tot = dict.fromkeys(L6_PROV_KEYS, 0.0)
        companies = set()
        for r in a.get('rows') or []:
            r = dict(r)
            r['krw_others'] = r.pop('krw_fx_effect', 0.0)       # 원화 역산 (환율차이 포함)
            r['local_others'] = (r.get('local_ending') or 0) - sum(
                r.get(f'local_{k}') or 0 for k in ('beginning', *L6_PROV_VAR_KEYS))
            rows.append(dict(r, company_name=r['company'], category=label, cat=cat, _o=order[cat]))
            companies.add(r['company'])
            for k in L6_PROV_KEYS:
                tot[k] += r.get(f'krw_{k}') or 0
        for k in L6_PROV_KEYS:
            total[k] += tot[k]
        cat_totals.append(dict({f'krw_{k}': v for k, v in tot.items()},
                               cat=cat, label=label, company_count=len(companies)))
    rows.sort(key=lambda r: (r['company_name'] or '', r['_o']))
    for r in rows:
        r.pop('_o', None)
    base = parts[0][2]
    errors = base.get('errors') or []
    for e in errors:
        if e.get('reason') == 'L3 시트 없음':
            e['reason'] = 'WCF 시트 없음'
    # 연결조정 — 당기말·전기말 = 연결정산표 최종값 − 패키지 합계, 기타 = 역산
    consol = _l6_prov_consol_adj(year, cat_totals)
    # 수기조정 — 손익인식·사용액·기타 사이 재분류만 (구분별 합 0, 전기말·당기말은 그대로)
    manual_all = _l6_prov_manual_adj(year)
    after_total = dict.fromkeys(L6_PROV_KEYS, 0.0)
    for c in cat_totals:
        m = manual_all.get(c['cat']) or {}
        ca = (consol.get('cats') or {}).get(c['cat']) or {}
        c['manual'] = m
        c['manual_sum'] = sum(m.values())
        c['consol'] = ca
        for k in L6_PROV_KEYS:
            c[f'pre_krw_{k}'] = c[f'krw_{k}'] + ((ca.get('krw') or {}).get(k) or 0.0)   # 연결조정 반영 후
            c[f'after_krw_{k}'] = c[f'pre_krw_{k}'] + m.get(k, 0.0)                     # + 수기조정
            after_total[k] += c[f'after_krw_{k}']
    agg = {
        'year': year, 'scanned': base.get('scanned') or 0,
        'with_data_count': len({r['company_name'] for r in rows}),
        'rows': rows, 'cat_totals': cat_totals, 'total': total, 'after_total': after_total,
        'consol': {k: v for k, v in consol.items() if k != 'cats'},
        'has_consol': bool(consol.get('cats')),
        'has_manual': any(c['manual'] for c in cat_totals),
        'manual_keys': list(L6_PROV_ADJ_KEYS),
        'errors': errors, 'rate_policy': base.get('rate_policy'),
    }
    _attach_l4_excel(agg, year, build_l6_provisions_excel, 'L6_1_충당부채변동', 'L6-1')
    return jsonify(agg)


L6_PROV_ADJ_KEYS = ('recognized', 'used', 'others')   # 수기조정 칸 (전기말·당기말은 고정)
L6_PROV_ADJ_TOL = 1.0                                  # 구분별 수기조정 합 허용 오차 (원)


def _l6_prov_consol_beg_manual(year):
    """{구분: 금액} — 충당부채 변동내역 전기말 연결조정 수기값 (원). 없으면 전년말 연결정산표로 계산."""
    return {cat: float(v) for cat, v in
            ((_load_note_agg_manuals().get('l6_prov_consol_beg') or {}).get(year) or {}).items()
            if v is not None}


def _l6_prov_tb_by_cat(ctx):
    """연결정산표 행 → {구분: {'final': 최종값, 'sum': 회사 합, 'journal': 연결조정+내부거래}} (부채 +)."""
    out = {}
    for r in (ctx or {}).get('result', {}).get('rows') or []:
        cat = _l6_prov_cat(str(r.get('code') or '').strip())
        if not cat or r.get('kind') != 'detail':
            continue
        o = out.setdefault(cat, {'final': 0.0, 'sum': 0.0, 'journal': 0.0, 'codes': []})
        o['final'] += float(r.get('final') or 0)
        o['sum'] += float(r.get('sum') or 0)
        o['journal'] += (float(r.get('cr_adj') or 0) - float(r.get('dr_adj') or 0)
                         + float(r.get('cr_int') or 0) - float(r.get('dr_int') or 0))
        o['codes'].append(str(r.get('code')).strip())
    return out


def _l6_prov_consol_adj(year, cat_totals):
    """충당부채 변동내역 구분별 연결조정 (원, 부채 +).
      당기말 = 보고 연결그룹 연결정산표 최종값 − 패키지(WCF) 당기말 합계
      전기말 = 수기값, 없으면 전년말(전년 4Q) 연결정산표 최종값 − 패키지 전기말 합계, 그것도 없으면 0
      손익인식·사용액 = 0 (필요하면 수기조정으로 옮김) / 기타 = 당기말 − 전기말
    패키지는 WCF 계정 분류를 쓰고 연결정산표는 TB 분류에 재분류 분개를 더하므로
    분개만 더하면 두 번 셈이 될 수 있어 최종값과의 차이로 구한다."""
    g = next((x for x in consol_list_groups() if (x.get('name') or '').strip() == MGMT_GROUP_NAME), None)
    if not g:
        return {'error': f"보고 연결그룹 '{MGMT_GROUP_NAME}' 이(가) 없어 연결조정을 계산하지 못했습니다."}
    try:
        cur = _l6_prov_tb_by_cat(_compute_group_internal(g['id'], year))
    except Exception as e:
        return {'error': f'연결정산표 계산 실패 — 연결조정 없이 표시합니다: {e}'}
    prior = _prior_q4_period(year)
    prev = None
    if prior and _valid_year(prior):
        try:
            prev = _l6_prov_tb_by_cat(_compute_group_internal(g['id'], prior))
        except Exception:
            prev = None
    manual_beg = _l6_prov_consol_beg_manual(year)
    by_cat = {c['cat']: c for c in cat_totals}
    cats = {}
    for cat, label in L6_PROV_CATS:
        pkg = by_cat.get(cat) or {}
        t = cur.get(cat) or {}
        pkg_end, pkg_beg = pkg.get('krw_ending') or 0.0, pkg.get('krw_beginning') or 0.0
        end = t.get('final', 0.0) - pkg_end
        if cat in manual_beg:
            beg, src = manual_beg[cat], '수기'
        elif prev is not None:
            beg, src = (prev.get(cat) or {}).get('final', 0.0) - pkg_beg, f'{prior} 연결정산표'
        else:
            beg, src = 0.0, '전기말 연결정산표 없음 — 필요하면 수기 입력'
        if not (t or pkg or (cat in manual_beg)):
            continue
        cats[cat] = {
            'label': label, 'codes': t.get('codes') or [],
            'tb_final': t.get('final', 0.0), 'tb_journal': t.get('journal', 0.0),
            'pkg_ending': pkg_end, 'beginning_source': src, 'beginning_manual': manual_beg.get(cat),
            'krw': {'beginning': beg, 'recognized': 0.0, 'used': 0.0, 'others': end - beg, 'ending': end},
        }
    return {'group': g.get('name'), 'prior_period': prior if prev is not None else None, 'cats': cats}


@app.route('/admin/note-aggregate/l6-provisions/consol-beg', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_l6_provisions_consol_beg():
    """충당부채 변동내역 전기말 연결조정 수기 입력 — {year, values: {구분: 금액}} (원).
    그 기간 값을 통째로 바꾼다. 빈 칸은 지우고(→ 전년말 연결정산표로 계산), 모두 비우면 삭제."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    cat_labels = dict(L6_PROV_CATS)
    vals = {}
    for cat, raw in (body.get('values') or {}).items():
        if cat not in cat_labels:
            return jsonify({'error': f'충당부채 구분이 올바르지 않습니다: {cat}'}), 400
        if raw in (None, ''):
            continue
        try:
            vals[cat] = _parse_manual_amount(raw)
        except ValueError:
            return jsonify({'error': f'{cat_labels[cat]} 전기말 연결조정: 금액을 숫자로 입력해주세요.'}), 400
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        sec = data.setdefault('l6_prov_consol_beg', {})
        if vals:
            sec[year] = vals
        else:
            sec.pop(year, None)
        if not sec:
            data.pop('l6_prov_consol_beg', None)
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f'[주석합산 L6-1] 전기말 연결조정 수기 {year} = {vals} ({session.get("username")})', flush=True)
    return jsonify({'ok': True, 'year': year, 'values': vals})


def _l6_prov_manual_adj(year):
    """{구분: {손익인식·사용액·기타: 금액}} — 충당부채 변동내역 수기조정 (원)."""
    out = {}
    for cat, vals in ((_load_note_agg_manuals().get('l6_prov_adj') or {}).get(year) or {}).items():
        out[cat] = {k: float(v) for k, v in (vals or {}).items()
                    if k in L6_PROV_ADJ_KEYS and v is not None}
    return out


@app.route('/admin/note-aggregate/l6-provisions/manual-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_l6_provisions_manual_adj():
    """충당부채 변동내역 수기조정 — {year, values: {구분: {recognized, used, others}}}.
    그 기간 값을 통째로 바꾼다 (빈값은 지움, 모두 비우면 삭제).
    구분마다 수기조정 합이 0 이어야 저장한다 — 당기말 − 전기말 은 바뀌지 않고 항목 사이로만 옮긴다."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    cat_labels = dict(L6_PROV_CATS)
    item_labels = dict(zip(L6_PROV_KEYS, ['전기말', '손익인식', '사용액', '기타', '당기말']))
    vals = {}
    for cat, items in (body.get('values') or {}).items():
        if cat not in cat_labels:
            return jsonify({'error': f'충당부채 구분이 올바르지 않습니다: {cat}'}), 400
        for k, raw in (items or {}).items():
            if raw in (None, ''):
                continue
            if k not in L6_PROV_ADJ_KEYS:
                return jsonify({'error': f'{cat_labels[cat]}: 전기말·당기말은 조정할 수 없습니다.'}), 400
            try:
                v = _parse_manual_amount(raw)
            except ValueError:
                return jsonify({'error': f'{cat_labels[cat]} {item_labels[k]}: 금액을 숫자로 입력해주세요.'}), 400
            if v:
                vals.setdefault(cat, {})[k] = v
    bad = [(cat, sum(v.values())) for cat, v in vals.items() if abs(sum(v.values())) >= L6_PROV_ADJ_TOL]
    if bad:
        return jsonify({'error': '수기조정 합이 0 이 아닙니다 — 당기말 − 전기말이 바뀌므로 저장하지 않았습니다. '
                                 + ', '.join(f'{cat_labels[c]} {d:,.0f}원' for c, d in bad),
                        'unbalanced': {c: d for c, d in bad}}), 400
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        sec = data.setdefault('l6_prov_adj', {})
        if vals:
            sec[year] = vals
        else:
            sec.pop(year, None)
        if not sec:
            data.pop('l6_prov_adj', None)
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f'[주석합산 L6-1] 수기조정 {year} = {vals} ({session.get("username")})', flush=True)
    return jsonify({'ok': True, 'year': year, 'values': vals})


@app.route('/admin/note-aggregate/a2-securities')
@require_permission('note.aggregate')
def admin_note_aggregate_a2_securities():
    """A2 유가증권 명세 회사 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '',
                    reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)

    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process_one(f):
        path = f.get('path')
        company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_a2_securities(path)
        dt = _time.time() - t0
        print(f'[주석합산 A2] {company} - {dt:.1f}초'
              + (f' (ERROR: {result.get("error")})' if result.get('error') else ''),
              flush=True)
        return {
            'company': company, 'currency': currency, 'spot': spot,
            'sheet_found': result.get('sheet_found'),
            'error': result.get('error'),
            'rows': result.get('rows') or [],
        }

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    t_total = _time.time()
    print(f'[주석합산 A2] 시작: {len(valid)}개 패키지, 워커 {workers}개', flush=True)
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process_one, valid) if r is not None]
    print(f'[주석합산 A2] 완료: {_time.time()-t_total:.1f}초', flush=True)

    # 행 평탄화 + KRW 환산 (회사 통화 기준 — 유가증권 명세에 통화 컬럼 없음)
    rows_out = []
    by_cur = {}
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co['rows']:
            local_cost = row.get('acquisition_cost') or 0
            local_book = row.get('book_amount') or 0
            krw_cost = local_cost * spot if spot else 0
            krw_book = local_book * spot if spot else 0
            rows_out.append({
                'company':       co['company'],
                'account':       row.get('account') or '',
                'investee':      row.get('investee') or '',
                'shares':        row.get('shares'),
                'ownership_pct': row.get('ownership_pct'),
                'currency':      cur,
                'local_cost':    local_cost,
                'local_book':    local_book,
                'spot':          spot,
                'krw_cost':      krw_cost,
                'krw_book':      krw_book,
            })
            t = by_cur.setdefault(cur, {'cost': 0.0, 'book': 0.0,
                                        'krw_cost': 0.0, 'krw_book': 0.0})
            t['cost']     += local_cost
            t['book']     += local_book
            t['krw_cost'] += krw_cost
            t['krw_book'] += krw_book

    rows_out.sort(key=lambda r: (r['company'] or '', r['account'] or '',
                                 r['investee'] or ''))
    grand_cost_krw = sum(r['krw_cost'] for r in rows_out)
    grand_book_krw = sum(r['krw_book'] for r in rows_out)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    with_rows = sum(1 for co in per_company if (co.get('rows') or []))

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'with_rows': with_rows,
        'rows': rows_out,
        'grand_cost_krw': grand_cost_krw,
        'grand_book_krw': grand_book_krw,
        'total_by_currency': by_cur,
        'errors': [{
            'company': r['company'],
            'reason': r.get('error') or 'A2 시트 없음',
        } for r in errors],
    }

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'A2_유가증권_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_a2_securities_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 A2] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


def _collect_files_for_year(year):
    """년도별 패키지 파일 수집 (중복 제거 + 권한 필터)."""
    uname = session.get('username')
    seen = set()
    files = []
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or '',
                    reverse=True):
        if f.get('year') != year:
            continue
        company = f.get('company')
        if not company or not _can_access_company(uname, company):
            continue
        norm = _norm_company_name(company)
        if norm in seen:
            continue
        seen.add(norm)
        files.append(f)
    return files


@app.route('/admin/note-aggregate/a3-investment-pl')
@require_permission('note.aggregate')
def admin_note_aggregate_a3_investment_pl():
    """A3 1. 투자부동산 관련 손익 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_a3_investment_property_pl(path)
        dt = _time.time() - t0
        print(f'[주석합산 A3-1] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {},
                'total': result.get('total')}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    item_keys = ['rental_revenue', 'operating_expenses', 'depreciation',
                 'fv_change', 'others']
    rows_out = []
    totals_krw = {k: 0.0 for k in item_keys}
    totals_krw['total'] = 0.0
    grand_total_krw = 0.0
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        if not any(v not in (None, 0) for v in items.values()):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        row = {'company': co['company'], 'currency': cur, 'spot': spot}
        local_total = 0.0
        krw_total = 0.0
        for k in item_keys:
            local = items.get(k) or 0
            krw = local * spot if spot else 0
            row[f'local_{k}'] = local
            row[f'krw_{k}']   = krw
            totals_krw[k] += krw
            local_total += local
            krw_total += krw
        row['local_total'] = local_total
        row['krw_total']   = krw_total
        totals_krw['total'] += krw_total
        grand_total_krw += krw_total
        rows_out.append(row)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company
              if r.get('error') or not r.get('sheet_found')]

    agg_data = {
        'year': year,
        'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'grand_total_krw': grand_total_krw,
        'totals_by_item_krw': totals_krw,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A3 시트 없음'} for r in errors],
    }
    _a3_pl_attach_cash_dep(agg_data, year)

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'A3_투자부동산손익_{year}_{len(per_company)}개사.xlsx'
        out_path = out_dir / excel_filename
        build_a3_investment_pl_excel(agg_data, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 A3-1] 엑셀 생성 실패: {e}', flush=True)

    agg_data['download_url'] = download_url
    agg_data['excel_filename'] = excel_filename
    return jsonify(agg_data)


A3_PL_DEP_CODES = ('4300304', '5300304')      # 투자부동산상각비 (판관비 / 매출원가)


def _cash_code_finals(ctx, period, codes):
    """현금정산표(_make_cash_result) 에서 cf_code 별 최종값(final) 합 → {code: 금액}."""
    cash = _make_cash_result(ctx, period)
    by_code = dict.fromkeys(codes, 0.0)
    for sec in cash.get('sections') or []:
        for row in sec.get('rows') or []:
            code = str(row.get('cf_code') or '').strip()
            if code in by_code:
                by_code[code] += float(row.get('final') or 0)
    return by_code


# 주석 8.4 감가상각비 합계 = 현금정산표 감가상각비(4300301·5300301) 최종값 합
DEP84_CASH_CODES = ('4300301', '5300301')
DEP84_SGA_LESS_CODE = '4300304'                  # 투자부동산상각비 (판관비)


def _dep84_sga_less(ctx):
    """연결정산표의 투자부동산상각비(4300304) 최종값."""
    return sum(float(r.get('final') or 0) for r in ctx['result']['rows']
               if str(r.get('code') or '').strip() == DEP84_SGA_LESS_CODE)


# 주석 9.2 무형자산상각액 합계 = 현금정산표 무형자산상각비
AMORT92_CASH_CODES = ('4300302', '5300302')


# 주석 20.1 장기차입금의 유동성대체 = 계열사 패키지 CF3 유동성장기차입금(2100201) '유동성대체' 제3자 합
CF3_NOTE_KEYS = ('2100201::유동성대체',)
CF1_NOTE_KEYS = ('1110401::유동성대체',          # 주석 20.1 단기대여금의 장기대여금 대체 — 패키지 CF1(대여금) 제3자
                 '1240601::유동성대체')          # 주석 20.1 예치보증금의 유동성대체 — 패키지 CF1 예치보증금 제3자


def _cf3_third(ctx, sheet_name='CF3_제3자', keys=CF3_NOTE_KEYS):
    """하위 연결그룹까지 내려가며 회사 패키지 CF1~3 제3자 금액을 더한다 (원). 반환 {키: 합계, 'by': {키: {회사: 금액}}}"""
    out = {k: 0.0 for k in keys}
    out['by'] = {k: {} for k in keys}

    def walk(c):
        sheet = ((c.get('agg') or {}).get('sheets') or {}).get(sheet_name) or {}
        files = {f.get('company') for f in c.get('files') or []}
        for k in keys:
            for co, v in ((sheet.get(k) or {}).get('by_company') or {}).items():
                if co in files and v:                    # 회사 패키지만 (하위 그룹 열 제외)
                    out[k] += float(v)
                    out['by'][k][co] = out['by'][k].get(co, 0.0) + float(v)
        for ru in c.get('rollups') or []:
            walk(ru['sub_result'])

    walk(ctx)
    return out


# 주석 11.3 퇴직급여에서 빼는 IFRS 적용회사 (확정급여채무는 12번 주석) — 태림·쌍용 연결그룹 전체와 인디에프
RET113_GROUPS, RET113_COMPANIES = ('태림', '쌍용'), ('인디에프',)
RET113_CASH_CODES, RET113_SGA_CODE = ('4300104', '5200104'), '4300104'


def _ret113_ifrs(ctx, period):
    """IFRS 적용회사의 퇴직급여 — {'total': 현금정산표 합, 'sga': 판관비 합, 'by': {이름: [현금정산표, 판관비]}} (원).
    그룹은 그 그룹의 연결 최종값, 회사는 소속 그룹 정산표의 회사 열."""
    by, heads = {}, tuple(_norm_co(x) for x in RET113_COMPANIES)

    def add(name, total, sga):
        e = by.setdefault(name, [0.0, 0.0])
        e[0] += total
        e[1] += sga

    def rows(c):
        return [r for r in c['result']['rows'] if str(r.get('code') or '').strip() == RET113_SGA_CODE]

    def walk(c):
        for co in (c.get('agg') or {}).get('companies') or []:
            name = co if isinstance(co, str) else co.get('company') or co.get('name') or ''
            if _norm_co(name).startswith(heads):
                cash = sum(float((r.get('companies') or {}).get(name) or 0)
                           for sec in _make_cash_result(c, period).get('sections') or [] for r in sec.get('rows') or []
                           if str(r.get('cf_code') or '').strip() in RET113_CASH_CODES)
                add(name, cash, sum(float((r.get('companies') or {}).get(name) or 0) for r in rows(c)))
        for ru in c.get('rollups') or []:
            s = ru['sub_result']
            gname = ((s.get('group') or {}).get('name') or '').strip()
            if gname in RET113_GROUPS:
                add(gname, sum(_cash_code_finals(s, period, RET113_CASH_CODES).values()),
                    sum(float(r.get('final') or 0) for r in rows(s)))
            else:
                walk(s)

    walk(ctx)
    miss = [x for x in RET113_GROUPS if x not in by] + [
        x for x in RET113_COMPANIES if not any(_norm_co(n).startswith(_norm_co(x)) for n in by)]
    if miss:
        raise RuntimeError(f"연결정산표에서 {', '.join(miss)} 자료를 찾지 못했습니다.")
    return {'total': sum(v[0] for v in by.values()), 'sga': sum(v[1] for v in by.values()), 'by': by}


# 주석 16 당기제품제조원가 = 계열사 패키지 당기총제조비용(5400000) 합 + 제품매출원가(4200102) 연결조정·내부거래
COGS16_MFG, COGS16_COGS = '5400000', '4200102'
COGS16_OTHER = ('4200104', '4200106')            # 공사·임대매출원가 — 제품매출원가 없이 이것만 있는 회사는 제외


def _cogs16_mfg(ctx):
    """하위 연결그룹까지 내려가며 회사별 당기총제조비용과 단계별 4200102 조정(차변−대변)을 더한다.
    공사원가처럼 제품매출원가로 가지 않는 제조비용(쌍용 등)은 기타매출원가 줄에 있으므로 뺀다.
    반환 {'gross', 'elim', 'excluded': {회사: 금액}} (원)"""
    out = {'gross': 0.0, 'elim': 0.0, 'excluded': {}}

    def walk(c):
        pl = ((c.get('agg') or {}).get('sheets') or {}).get('PL_MF') or {}
        val = lambda code, co: float(((pl.get(code) or {}).get('by_company') or {}).get(co) or 0)
        for co in (pl.get(COGS16_MFG) or {}).get('by_company') or {}:
            v = val(COGS16_MFG, co)
            if not val(COGS16_COGS, co) and any(val(x, co) for x in COGS16_OTHER):
                if v:
                    out['excluded'][co] = v
            else:
                out['gross'] += v
        for r in c['result']['rows']:
            if str(r.get('code') or '').strip() == COGS16_COGS:
                out['elim'] += sum(s * float(r.get(k) or 0) for k, s in
                                   (('dr_adj', 1), ('cr_adj', -1), ('dr_int', 1), ('cr_int', -1)))
        for ru in c.get('rollups') or []:
            walk(ru['sub_result'])

    walk(ctx)
    return out


def _tax18_adj(ctx):
    """주석 18 법인세 — 하위 연결그룹까지 내려가며 단계별 연결조정·내부거래(차변−대변)를 더한다.
    반환 {'dt': {'유동','비유동'} 이연법인세자산−부채 조정, 'dt_entries': [['유동'|'비유동', 차변−대변]] 그 조정의 분개별 금액, 'cost': 법인세비용 조정, 'ebt': 세전이익 조정,
          'pkg': {회사: [세전이익, 법인세비용, 이연법인세 순액]} 패키지 재무제표 값 — TX 시트와 비교용} (원)"""
    out = {'dt': {'유동': 0.0, '비유동': 0.0}, 'dt_entries': [], 'cost': 0.0, 'ebt': 0.0, 'pkg': {}}

    def walk(c):
        sheets = (c.get('agg') or {}).get('sheets') or {}
        for sheet, code, i, sign in (('PL_MF', '4700003', 0, 1), ('PL_MF', '4800001', 1, 1), ('BS', '1110505', 2, 1),
                                     ('BS', '1240605', 2, 1), ('BS', '2100604', 2, -1), ('BS', '2200701', 2, -1)):
            for co, v in (((sheets.get(sheet) or {}).get(code) or {}).get('by_company') or {}).items():
                out['pkg'].setdefault(co, [0.0, 0.0, 0.0])[i] += sign * float(v or 0)
        kinds = {}                                     # 이연법인세 계정코드 → 유동/비유동
        for r in c['result']['rows']:
            code, name = str(r.get('code') or '').strip(), str(r.get('name') or '')
            if code == '4700003':
                out['ebt'] += float(r.get('final') or 0) - float(r.get('sum') or 0)
            if r.get('kind') != 'detail':
                continue
            d = sum(s * float(r.get(k) or 0) for k, s in (('dr_adj', 1), ('cr_adj', -1), ('dr_int', 1), ('cr_int', -1)))
            if code[:1] in ('1', '2') and '이연법인세' in name:
                kinds[code] = '유동' if '유동성' in name and '비유동' not in name else '비유동'
                out['dt'][kinds[code]] += d
            elif code == '4800001':
                out['cost'] += d
        for e in (c.get('adjustment_entries') or []) + (c.get('intercompany_entries') or []):
            for side, s in (('debit', 1), ('credit', -1)):
                k, v = kinds.get(str(e.get(f'{side}_code') or '').strip()), s * float(e.get(f'{side}_amt') or 0)
                if k and v:
                    out['dt_entries'].append([k, v])
        for ru in c.get('rollups') or []:
            walk(ru['sub_result'])

    walk(ctx)
    return out


GUAR103_CODE = '2100709'               # 주석 10.3 지급보증충당부채 = 글로벌세아(개별) 유동성기타충당부채


def _guar103(ctx):
    """주석 10.3 지급보증충당부채 = 글로벌세아 개별 2100709 + 연결정산표 2100709 연결조정·내부거래(대변−차변).
    금액이 다른 회사의 2100709 잔액과 똑같은 조정은 그 회사 몫(쌍용건설 → 금융보증충당부채 재분류 등)이라 뺀다.
    반환 {'own', 'adj', 'skipped': [금액], 'amount'} (원)"""
    by = (((((ctx.get('agg') or {}).get('sheets') or {}).get('BS') or {}).get(GUAR103_CODE) or {})
          .get('by_company') or {})
    if MGMT_GROUP_NAME not in by:
        raise RuntimeError(f"'{MGMT_GROUP_NAME}' 개별 재무제표에 {GUAR103_CODE} 금액이 없습니다.")
    own = float(by[MGMT_GROUP_NAME] or 0)

    def balance(c):
        return sum(float(r.get('final') or 0) for r in c['result']['rows']
                   if str(r.get('code') or '').strip() == GUAR103_CODE)

    others = [float(v or 0) for co, v in by.items() if co != MGMT_GROUP_NAME]
    others += [balance(ru['sub_result']) for ru in ctx.get('rollups') or []]
    adj = sum(s * float(r.get(k) or 0) for r in ctx['result']['rows']
              if str(r.get('code') or '').strip() == GUAR103_CODE
              for k, s in (('cr_adj', 1), ('cr_int', 1), ('dr_adj', -1), ('dr_int', -1)))
    skipped = []
    for e in (ctx.get('adjustment_entries') or []) + (ctx.get('intercompany_entries') or []):
        for side, s in (('credit', 1), ('debit', -1)):
            v = s * float(e.get(f'{side}_amt') or 0)
            if str(e.get(f'{side}_code') or '').strip() != GUAR103_CODE or not v:
                continue
            hit = next((i for i, o in enumerate(others) if o and abs(v + o) < 1), None)
            if hit is not None:
                others.pop(hit)
                skipped.append(v)
    adj -= sum(skipped)
    return {'own': own, 'adj': adj, 'skipped': skipped, 'amount': own + adj}


def _a3_pl_attach_cash_dep(agg, year):
    """A3 1. 투자부동산 관련 손익 — 감가상각비 합계는 패키지 합이 아니라
    글로벌세아(MGMT_GROUP_NAME) 현금정산표의 투자부동산상각비(4300304·5300304) 최종값 합.
      현금정산표는 상각비를 가산(+)으로, A3 시트는 비용(−)으로 적으므로 부호를 바꿔 넣는다.
    회사별 명세는 패키지 값 그대로, 합계(totals_by_item_krw·grand_total_krw)만 바꾼다.
    현금정산표를 못 구하면 패키지 합을 그대로 두고 cash_dep.error 에 사유."""
    tot = agg.setdefault('totals_by_item_krw', {})
    pkg = float(tot.get('depreciation') or 0)
    info = {'group': MGMT_GROUP_NAME, 'codes': list(A3_PL_DEP_CODES), 'package_depreciation': pkg,
            'by_code': {}, 'depreciation': None, 'error': None}
    try:
        g = next((g for g in consol_list_groups() if (g.get('name') or '').strip() == MGMT_GROUP_NAME), None)
        if not g:
            raise RuntimeError(f"'{MGMT_GROUP_NAME}' 연결그룹을 찾을 수 없습니다.")
        ctx = _compute_group_internal(g['id'], year)
        if not (ctx.get('files') or []):
            raise RuntimeError(f'{year} 연결 자료가 없습니다.')
        by_code = _cash_code_finals(ctx, year, A3_PL_DEP_CODES)
        info['by_code'] = by_code
        info['depreciation'] = -sum(by_code.values())
    except Exception as e:  # noqa: BLE001
        info['error'] = str(e)
        print(f'[주석합산 A3-1] 현금정산표 상각비 실패: {e}', flush=True)
    if info['depreciation'] is not None:
        diff = info['depreciation'] - pkg
        tot['depreciation'] = info['depreciation']
        tot['total'] = float(tot.get('total') or 0) + diff
        agg['grand_total_krw'] = float(agg.get('grand_total_krw') or 0) + diff
    agg['cash_dep'] = info


def _aggregate_a3_land_value(year, extractor, log_tag):
    """A3 2-1 / 3-1 공통: 단일 금액 + YN 합산기."""
    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extractor(path)
        dt = _time.time() - t0
        print(f'[주석합산 {log_tag}] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'yn': result.get('yn'),
                'amount': result.get('amount')}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    by_cur = {}
    yes_count = with_amount_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        yn = (co.get('yn') or '').upper()
        amount = co.get('amount')
        if yn == 'YES':
            yes_count += 1
        # 금액이 있고 0이 아닌 회사만 합산 결과에 포함
        if amount is None or amount == 0:
            continue
        with_amount_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        krw = amount * spot if spot else 0
        rows_out.append({
            'company': co['company'], 'yn': co.get('yn') or '',
            'currency': cur, 'local': amount, 'spot': spot, 'krw': krw,
        })
        t = by_cur.setdefault(cur, {'local': 0.0, 'krw': 0.0})
        t['local'] += amount; t['krw'] += krw

    rows_out.sort(key=lambda r: r['company'] or '')
    grand_total_krw = sum(r['krw'] for r in rows_out)
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]

    return {
        'year': year, 'scanned': len(per_company),
        'yes_count': yes_count,
        'with_amount_count': with_amount_count,
        'rows': rows_out, 'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A3 시트 없음'} for r in errors],
    }


@app.route('/admin/note-aggregate/a3-land-investment')
@require_permission('note.aggregate')
def admin_note_aggregate_a3_land_investment():
    """A3 2-1. 투자부동산(토지) 공시지가 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_a3_land_value(year, extract_a3_land_value_investment, '2-1')

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'A3_투자부동산토지공시지가_{year}_{agg["scanned"]}개사.xlsx'
        out_path = out_dir / excel_filename
        build_a3_land_investment_excel(agg, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 A3-2-1] 엑셀 생성 실패: {e}', flush=True)
    agg['download_url'] = download_url
    agg['excel_filename'] = excel_filename
    return jsonify(agg)


@app.route('/admin/note-aggregate/a3-land-ppe')
@require_permission('note.aggregate')
def admin_note_aggregate_a3_land_ppe():
    """A3 3-1. 유형자산(토지) 공시지가 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_a3_land_value(year, extract_a3_land_value_ppe, '3-1')

    download_url = None
    excel_filename = None
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        excel_filename = f'A3_유형자산토지공시지가_{year}_{agg["scanned"]}개사.xlsx'
        out_path = out_dir / excel_filename
        build_a3_land_ppe_excel(agg, out_path)
        download_url = url_for('download_note_aggregate', filename=excel_filename)
    except Exception as e:
        print(f'[주석합산 A3-3-1] 엑셀 생성 실패: {e}', flush=True)
    agg['download_url'] = download_url
    agg['excel_filename'] = excel_filename
    return jsonify(agg)


_A4_TYPE_KEYS_LIST = ['architecture', 'civil', 'plant', 'hydrogen', 'others']
_A4_TYPE_LABELS = {'architecture': '건축', 'civil': '토목', 'plant': '플랜트',
                   'hydrogen': '수소충전소', 'others': 'Others'}


def _a4_process_packages(year, extractor, log_tag, rate_type='avg'):
    """A4 회사별 추출 공통 헬퍼.

    rate_type:
      'avg'  — P&L 성격 (1번 잔액 변동, 2번 공사손익)
                avg 우선순위: 중앙 fx[avg] → 패키지 fx_avg → KRW면 1.0
      'spot' — 재무상태표 성격 (3번 계약자산·부채)
                spot 우선순위: 중앙 fx[spot] → 패키지 fx_spot_current → KRW면 1.0

    반환 키는 호환성을 위해 'spot'으로 유지, 'rate_type'으로 실제 환율 종류 표시.
    """
    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        if rate_type == 'spot':
            rate = (central_current.get(currency) or {}).get('spot') \
                   or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        else:
            rate = (central_current.get(currency) or {}).get('avg') \
                   or ex.get('fx_avg') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extractor(path)
        dt = _time.time() - t0
        print(f'[주석합산 {log_tag}] {company} - {dt:.1f}초 ({rate_type}={rate})',
              flush=True)
        return {'company': company, 'currency': currency,
                'spot': rate, 'rate_type': rate_type,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {}}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]
    return per_company


@app.route('/admin/note-aggregate/a4-construction-balance')
@require_permission('note.aggregate')
def admin_note_aggregate_a4_construction_balance():
    """A4 1. 공사계약 잔액 변동 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    per_company = _a4_process_packages(
        year, extract_a4_construction_balance, 'A4-1')

    rows_out = []
    by_cur = {}
    item_keys = ['beginning', 'variance', 'profit', 'others', 'ending']
    totals_krw = {k: 0.0 for k in item_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        # 데이터가 모두 0이면 입력 안 한 것으로 간주
        has_any = any(any(v != 0 for v in d.values()) for d in items.values())
        if not has_any:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for type_key in _A4_TYPE_KEYS_LIST:
            d = items.get(type_key) or {}
            # 해당 공사종류가 모두 0이면 행 생략 (가독성)
            if not any(d.get(k) for k in item_keys):
                continue
            row = {'company': co['company'],
                   'type_key':  type_key,
                   'type_label': _A4_TYPE_LABELS.get(type_key, type_key),
                   'currency':  cur, 'spot': spot}
            for k in item_keys:
                local = d.get(k) or 0
                krw = local * spot if spot else 0
                row[f'local_{k}'] = local
                row[f'krw_{k}']   = krw
                totals_krw[k] += krw
                t = by_cur.setdefault(cur, {f'local_{x}': 0.0 for x in item_keys})
                t.setdefault(f'krw_{k}', 0.0)
                t.setdefault(f'local_{k}', 0.0)
                t[f'local_{k}'] += local
                t[f'krw_{k}']   += krw
            rows_out.append(row)

    rows_out.sort(key=lambda r: (r['company'] or '', r['type_key'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg_data = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'krw_beginning': totals_krw['beginning'],
        'krw_variance':  totals_krw['variance'],
        'krw_profit':    totals_krw['profit'],
        'krw_others':    totals_krw['others'],
        'krw_ending':    totals_krw['ending'],
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A4 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg_data, year, build_a4_construction_balance_excel,
                     'A4_공사잔액변동', 'A4-1')
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/a4-construction-profit')
@require_permission('note.aggregate')
def admin_note_aggregate_a4_construction_profit():
    """A4 2. 공사손익 합산 JSON (Pivot)."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    per_company = _a4_process_packages(
        year, extract_a4_construction_profit, 'A4-2')

    type_keys = ['architecture', 'civil', 'plant', 'hydrogen', 'others', 'total']
    item_keys = ['accumulated_revenue', 'accumulated_cost', 'accumulated_income']
    item_labels = {
        'accumulated_revenue': '누적공사수익',
        'accumulated_cost':    '누적공사원가',
        'accumulated_income':  '누적공사손익',
    }

    rows_out = []
    totals_krw = {item: {tk: 0.0 for tk in type_keys} for item in item_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        has_any = any(any(v != 0 for v in (items.get(ik) or {}).values())
                      for ik in item_keys)
        if not has_any:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for ik in item_keys:
            d = items.get(ik) or {}
            if not any(d.get(tk) for tk in type_keys):
                continue
            row = {'company': co['company'],
                   'item_key': ik, 'item_label': item_labels[ik],
                   'currency': cur, 'spot': spot}
            for tk in type_keys:
                local = d.get(tk) or 0
                krw = local * spot if spot else 0
                row[f'local_{tk}'] = local
                row[f'krw_{tk}']   = krw
                totals_krw[ik][tk] += krw
            rows_out.append(row)

    rows_out.sort(key=lambda r: (r['company'] or '', r['item_key'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg_data = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_krw': totals_krw,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A4 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg_data, year, build_a4_construction_profit_excel,
                     'A4_공사손익', 'A4-2')
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/a4-contract-balance')
@require_permission('note.aggregate')
def admin_note_aggregate_a4_contract_balance():
    """A4 3. 계약자산 및 계약부채 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    # A4-3 계약자산·부채는 재무상태표 성격이므로 spot 환율 사용
    per_company = _a4_process_packages(
        year, extract_a4_contract_balance, 'A4-3', rate_type='spot')

    item_keys = ['receivable', 'payable', 'advance']
    rows_out = []
    by_cur = {}
    totals_krw = {k: 0.0 for k in item_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        has_any = any(any(v != 0 for v in d.values()) for d in items.values())
        if not has_any:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for type_key in _A4_TYPE_KEYS_LIST:
            d = items.get(type_key) or {}
            if not any(d.get(k) for k in item_keys):
                continue
            row = {'company': co['company'],
                   'type_key': type_key,
                   'type_label': _A4_TYPE_LABELS.get(type_key, type_key),
                   'currency': cur, 'spot': spot}
            for k in item_keys:
                local = d.get(k) or 0
                krw = local * spot if spot else 0
                row[f'local_{k}'] = local
                row[f'krw_{k}']   = krw
                totals_krw[k] += krw
                t = by_cur.setdefault(cur, {})
                t.setdefault(f'local_{k}', 0.0)
                t.setdefault(f'krw_{k}', 0.0)
                t[f'local_{k}'] += local
                t[f'krw_{k}']   += krw
            rows_out.append(row)

    rows_out.sort(key=lambda r: (r['company'] or '', r['type_key'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg_data = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'krw_receivable': totals_krw['receivable'],
        'krw_payable':    totals_krw['payable'],
        'krw_advance':    totals_krw['advance'],
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A4 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg_data, year, build_a4_contract_balance_excel,
                     'A4_계약자산부채', 'A4-3')
    return jsonify(agg_data)


_A5_ASSET_KEYS_LIST = ['property', 'vehicle', 'equipment', 'others']
_A5_ASSET_LABELS = {'property': '부동산', 'vehicle': '차량운반구',
                    'equipment': '건설장비', 'others': '기타'}
A5_ROU_ITEM_KEYS = ['beginning', 'acquisition', 'disposal', 'depreciation', 'others', 'ending']
A5_ROU_ITEM_LABELS = {'beginning': '기초', 'acquisition': '취득', 'disposal': '처분',
                      'depreciation': '상각', 'others': '기타', 'ending': '기말'}
A5_ROU_CODE = '1240610'          # 사용권자산 (감가상각누계액 포함 순액)
A5_ROU_TOL = 1.0                 # 기말 연결조정 합계 대조 허용 차이 (원)


def _a5_rou_journal_target(period):
    """그 기간 각 연결그룹 연결정산표의 사용권자산(1240610) 연결조정 · 내부거래 (차변 − 대변, KRW).
    반환: (합계, [{group, adj, inter, total}], 분개가 있는 그룹 수)"""
    from consol_schema import get_journal as _gj
    groups, total, n = [], 0.0, 0
    for g in consol_list_groups():
        rec = _gj(g['id'], period) or {}
        if (rec.get('adjustment_entries') or rec.get('intercompany_entries')):
            n += 1
        sums = {}
        for kind, key in (('adj', 'adjustment_entries'), ('inter', 'intercompany_entries')):
            v = 0.0
            for e in rec.get(key) or []:
                if str(e.get('debit_code') or '').strip() == A5_ROU_CODE:
                    v += float(e.get('debit_amt') or 0)
                if str(e.get('credit_code') or '').strip() == A5_ROU_CODE:
                    v -= float(e.get('credit_amt') or 0)
            sums[kind] = v
        if abs(sums['adj']) >= 0.5 or abs(sums['inter']) >= 0.5:
            groups.append({'group': g.get('name') or g['id'], 'adj': sums['adj'], 'inter': sums['inter'],
                           'total': sums['adj'] + sums['inter']})
            total += sums['adj'] + sums['inter']
    return total, groups, n


def _a5_rou_manual_adj(year):
    """{자산종류: {항목: 금액}} — 사용권자산 변동내역 자산종류별 연결조정 수기값."""
    data = _load_note_agg_manuals()
    out = {}
    for ak, vals in ((data.get('a5_rou_adj') or {}).get(year) or {}).items():
        out[ak] = {k: float(v) for k, v in (vals or {}).items() if v is not None}
    return out


def _a5_rou_attach_consol_adj(agg, year):
    """자산종류별 합계 아래 — 자산종류별 연결조정(모두 수기) / 연결조정 반영 후.
      기말 연결조정 합계 = 각 연결그룹 연결정산표 사용권자산(1240610) 연결조정 + 내부거래 — 저장할 때 대조
      기초 = 수기 (전기 자료가 없어 대조하지 않음)"""
    target, groups, n = _a5_rou_journal_target(year)
    manual_all = _a5_rou_manual_adj(year)
    keys = A5_ROU_ITEM_KEYS
    base = {a['asset_key']: a for a in agg.get('total_by_asset') or []}
    rows, after = [], []
    for ak in _A5_ASSET_KEYS_LIST:
        m = manual_all.get(ak) or {}
        r = dict({'asset_key': ak, 'asset_label': _A5_ASSET_LABELS[ak], 'manual': m},
                 **{f'krw_{k}': m.get(k, 0.0) for k in keys})
        rows.append(r)
        b = base.get(ak) or {}
        if b or m:
            after.append(dict({'asset_key': ak, 'asset_label': _A5_ASSET_LABELS[ak],
                               'companies': b.get('companies')},
                              **{f'krw_{k}': (b.get(f'krw_{k}') or 0.0) + r[f'krw_{k}'] for k in keys}))
    tot = lambda rs: {f'krw_{k}': sum(x[f'krw_{k}'] for x in rs) for k in keys}
    adj_total = tot(rows)
    diff = adj_total['krw_ending'] - target
    agg['consol_adj'] = {
        'code': A5_ROU_CODE, 'target_ending': target, 'groups': groups, 'journal_groups': n,
        'rows': rows, 'total': adj_total, 'has_manual': bool(manual_all),
        'ending_diff': diff, 'ending_ok': abs(diff) < A5_ROU_TOL,
        'after_rows': after, 'after_total': tot(after),
    }


def _a5_rou_after_flat(agg):
    """사용권자산 변동 연결조정 반영 후 값을 DSD 매핑용 평평한 키로 — krw_after_{자산종류}_{항목}.
    자료가 없는 자산종류도 0 으로 둔다 (틀의 행을 '-' 로). 연결조정 결과가 없으면 빈 dict (매핑이 오류로 표시)."""
    ca = agg.get('consol_adj') or {}
    if 'after_rows' not in ca:
        return {}
    by = {r['asset_key']: r for r in ca['after_rows']}
    return {f'krw_after_{ak}_{k}': float((by.get(ak) or {}).get(f'krw_{k}') or 0)
            for ak in _A5_ASSET_KEYS_LIST for k in A5_ROU_ITEM_KEYS}


@app.route('/admin/note-aggregate/a5-rou-changes/manual-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_a5_rou_manual_adj():
    """사용권자산 변동내역 자산종류별 연결조정 수기 입력 — {year, values: {자산종류: {beginning, ..., ending}}}.
    그 기간 값을 통째로 바꾼다 (빈값인 항목은 지움). 값이 있으면 기말 연결조정 합계가
    연결정산표 사용권자산(1240610) 연결조정 + 내부거래와 같아야 저장한다. 모두 비우면 삭제."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    vals = {}
    for ak, items in (body.get('values') or {}).items():
        if ak not in _A5_ASSET_LABELS:
            return jsonify({'error': f'자산 종류가 올바르지 않습니다: {ak}'}), 400
        for k, raw in (items or {}).items():
            if k not in A5_ROU_ITEM_KEYS or raw in (None, ''):
                continue
            try:
                vals.setdefault(ak, {})[k] = _parse_manual_amount(raw)
            except ValueError:
                return jsonify({'error': f'{_A5_ASSET_LABELS[ak]} {A5_ROU_ITEM_LABELS[k]}: 금액을 숫자로 입력해주세요.'}), 400
    if vals:
        target, _groups, _n = _a5_rou_journal_target(year)
        ending = sum(v.get('ending', 0.0) for v in vals.values())
        if abs(ending - target) >= A5_ROU_TOL:
            return jsonify({'error': (f'기말 연결조정 합계 {ending:,.0f}원이 연결정산표 사용권자산({A5_ROU_CODE}) '
                                      f'연결조정 + 내부거래 {target:,.0f}원과 다릅니다 (차이 {ending - target:,.0f}원). '
                                      '저장하지 않았습니다.'),
                            'target_ending': target, 'ending': ending}), 400
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        sec = data.setdefault('a5_rou_adj', {})
        if vals:
            sec[year] = vals
        else:
            sec.pop(year, None)
        if not sec:
            data.pop('a5_rou_adj', None)
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f'[주석합산 A5-1] 연결조정 수기 {year} = {vals} ({session.get("username")})', flush=True)
    return jsonify({'ok': True, 'year': year, 'values': vals})


@app.route('/admin/note-aggregate/a5-rou-changes')
@require_permission('note.aggregate')
def admin_note_aggregate_a5_rou_changes():
    """A5 1. 사용권자산의 변동내역 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    per_company = _a4_process_packages(  # A4용 헬퍼 재사용 (구조 동일)
        year, extract_a5_rou_changes, 'A5-1')

    rows_out = []
    by_cur = {}
    item_keys = ['beginning', 'acquisition', 'disposal',
                 'depreciation', 'others', 'ending']
    totals_krw = {k: 0.0 for k in item_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        has_any = any(any(v != 0 for v in d.values()) for d in items.values())
        if not has_any:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for asset_key in _A5_ASSET_KEYS_LIST:
            d = items.get(asset_key) or {}
            if not any(d.get(k) for k in item_keys):
                continue
            row = {'company': co['company'],
                   'asset_key': asset_key,
                   'asset_label': _A5_ASSET_LABELS.get(asset_key, asset_key),
                   'currency': cur, 'spot': spot}
            for k in item_keys:
                local = d.get(k) or 0
                krw = local * spot if spot else 0
                row[f'local_{k}'] = local
                row[f'krw_{k}']   = krw
                totals_krw[k] += krw
                t = by_cur.setdefault(cur, {})
                t.setdefault(f'local_{k}', 0.0)
                t.setdefault(f'krw_{k}', 0.0)
                t[f'local_{k}'] += local
                t[f'krw_{k}']   += krw
            rows_out.append(row)

    rows_out.sort(key=lambda r: (r['company'] or '', r['asset_key'] or ''))
    # 자산종류별 KRW 합계 (부동산·차량운반구·건설장비·기타 순, 값 있는 종류만)
    total_by_asset = []
    for asset_key in _A5_ASSET_KEYS_LIST:
        sub = [r for r in rows_out if r['asset_key'] == asset_key]
        if sub:
            total_by_asset.append(dict(
                {'asset_key': asset_key, 'asset_label': _A5_ASSET_LABELS.get(asset_key, asset_key),
                 'companies': len(sub)},
                **{f'krw_{k}': sum(r[f'krw_{k}'] for r in sub) for k in item_keys}))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg_data = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'total_by_asset': total_by_asset,
        'krw_beginning':    totals_krw['beginning'],
        'krw_acquisition':  totals_krw['acquisition'],
        'krw_disposal':     totals_krw['disposal'],
        'krw_depreciation': totals_krw['depreciation'],
        'krw_others':       totals_krw['others'],
        'krw_ending':       totals_krw['ending'],
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A5 시트 없음'} for r in errors],
    }
    _a5_rou_attach_consol_adj(agg_data, year)
    _attach_l4_excel(agg_data, year, build_a5_rou_changes_excel,
                     'A5_사용권자산변동', 'A5-1')
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/a5-lease-pl')
@require_permission('note.aggregate')
def admin_note_aggregate_a5_lease_pl():
    """A5 2. 리스계약 관련 손익 합산 JSON.
    리스(K-IFRS 1116)는 IFRS 적용회사만 — 합산 대상은 L3-1 과 같은 IFRS 적용회사(태림 연결그룹 + 쌍용건설·인디에프).
    그 밖의 회사(Tegra 등 K-GAAP)는 패키지에 값을 넣었어도 합산하지 않고 excluded 로 보여준다."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_a5_lease_pl(path)
        dt = _time.time() - t0
        print(f'[주석합산 A5-2] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {},
                'total': result.get('total')}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        scanned_all = [r for r in exr.map(_process, valid) if r is not None]
    ifrs_names = {f.get('company') for f in _l31_files(year)}
    per_company = [r for r in scanned_all if r['company'] in ifrs_names]
    # IFRS 미적용 회사가 넣은 값 — 합산 제외 (화면·엑셀에 표시만)
    excluded = []
    for co in scanned_all:
        if co['company'] in ifrs_names or co.get('error') or not co.get('sheet_found'):
            continue
        its = co.get('items') or {}
        if any(v not in (None, 0) for v in its.values()):
            sp = co.get('spot') or 0
            excluded.append({'company': co['company'], 'currency': co['currency'],
                             'local_total': sum(v or 0 for v in its.values()),
                             'krw_total': sum((v or 0) * sp for v in its.values())})
    excluded.sort(key=lambda r: r['company'] or '')

    item_keys = ['depreciation', 'interest', 'short_term', 'low_value',
                 'variable', 'disposal_gain']
    rows_out = []
    totals_krw = {k: 0.0 for k in item_keys}
    grand_total_krw = 0.0
    by_cur = {}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        if not any(v not in (None, 0) for v in items.values()):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        row = {'company': co['company'], 'currency': cur, 'spot': spot}
        local_total = 0.0
        krw_total = 0.0
        for k in item_keys:
            local = items.get(k) or 0
            krw = local * spot if spot else 0
            row[f'local_{k}'] = local
            row[f'krw_{k}']   = krw
            totals_krw[k] += krw
            local_total += local
            krw_total   += krw
            t = by_cur.setdefault(cur, {})
            t.setdefault(f'local_{k}', 0.0)
            t.setdefault(f'krw_{k}', 0.0)
            t[f'local_{k}'] += local
            t[f'krw_{k}']   += krw
        row['local_total'] = local_total
        row['krw_total']   = krw_total
        grand_total_krw += krw_total
        rows_out.append(row)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg_data = {
        'year': year, 'scanned': len(scanned_all),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_by_item_krw': totals_krw,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'ifrs_scope': 'IFRS 적용회사 (태림 연결그룹 + 쌍용건설·인디에프)',
        'ifrs_count': len(per_company),
        'excluded': excluded,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A5 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg_data, year, build_a5_lease_pl_excel,
                     'A5_리스손익', 'A5-2')
    return jsonify(agg_data)


@app.route('/admin/note-aggregate/a6-derivatives')
@require_permission('note.aggregate')
def admin_note_aggregate_a6_derivatives():
    """A6 1. 파생상품평가손익 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_a6_derivatives(path)
        dt = _time.time() - t0
        print(f'[주석합산 A6] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'rows': result.get('rows') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    by_cur = {}
    grand_gain_krw = 0.0
    grand_loss_krw = 0.0
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        co_rows = co.get('rows') or []
        if not co_rows:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co_rows:
            gain = row.get('gain') or 0
            loss = row.get('loss') or 0
            gain_krw = gain * spot if spot else 0
            loss_krw = loss * spot if spot else 0
            rows_out.append({
                'company':    co['company'],
                'type':       row.get('type') or '',
                'currency':   cur,
                'spot':       spot,
                'local_gain': gain,
                'local_loss': loss,
                'krw_gain':   gain_krw,
                'krw_loss':   loss_krw,
            })
            grand_gain_krw += gain_krw
            grand_loss_krw += loss_krw
            t = by_cur.setdefault(cur, {'gain': 0.0, 'loss': 0.0,
                                        'gain_krw': 0.0, 'loss_krw': 0.0})
            t['gain']     += gain
            t['loss']     += loss
            t['gain_krw'] += gain_krw
            t['loss_krw'] += loss_krw

    rows_out.sort(key=lambda r: (r['company'] or '', r['type'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg_data = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'grand_gain_krw': grand_gain_krw,
        'grand_loss_krw': grand_loss_krw,
        'grand_net_krw':  grand_gain_krw - grand_loss_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A6 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg_data, year, build_a6_derivatives_excel,
                     'A6_파생상품평가', 'A6')
    return jsonify(agg_data)


_A7_TYPE_LABELS = {'subsidiary': '종속회사 (Subsidiaries)',
                   'other':      '기타지분법 (Other Equity Method)'}


# F1 유형자산(CF4) · F2 무형자산(CF4-1) — 같은 코드, 설정만 다르다
FX_KINDS = {
    'f1': {'api': 'f1-ppe', 'sheet': 'CF4', 'sections': F1_SECTIONS, 'tag': 'F1-1',
           'title': 'F1 1. 유형자산 변동', 'name': '유형자산', 'excel': 'F1_유형자산변동',
           'adj_key': 'f1_ppe_adj', 'net_adj_key': 'f1_net_adj', 'net_cats': F1_NET_CATS,
           'net_title': '유형자산 순액 변동 (연결조정 반영 후 · 취득가액 − 감가상각누계액 − 손상차손누계액)'},
    'f2': {'api': 'f2-intangible', 'sheet': 'CF4-1', 'sections': F2_SECTIONS, 'tag': 'F2-1',
           'title': 'F2 1. 무형자산 변동', 'name': '무형자산', 'excel': 'F2_무형자산변동',
           'adj_key': 'f2_intangible_adj', 'net_adj_key': 'f2_net_adj', 'net_cats': F2_NET_CATS,
           'net_title': '무형자산 순액 변동 (연결조정 반영 후 장부가액)'},
}


@app.route('/admin/note-aggregate/f1-ppe')
@require_permission('note.aggregate')
def admin_note_aggregate_f1_ppe():
    """F1 1. 유형자산 변동 — 연결정산표에 포함되는 회사 패키지의 CF4 시트 1. 취득가액 / 2. 감가상각누계액 /
    3. 손상차손누계액 변동표를 계정(코드)별로 합산.
    환율: 기초=전기말 spot / 변동=avg / 기말=당기말 spot, 환율변동효과 = 기말 − (기초 + Σ 변동)."""
    return _fx_aggregate_route('f1')


@app.route('/admin/note-aggregate/f2-intangible')
@require_permission('note.aggregate')
def admin_note_aggregate_f2_intangible():
    """F2 1. 무형자산 변동 — 패키지 CF4-1 시트 '1. 장부가액 변동'을 계정(코드)별로 합산 (F1 과 같은 규칙)."""
    return _fx_aggregate_route('f2')


# ── F2 2. 영업권 명세
GOODWILL_CODE = '1230506'
GOODWILL_ORACLE_CODE = '12090101'                # 세아상역 OracleTB 영업권(GOODWILL)
GOODWILL_ADJ_KEY = 'f2_goodwill_adj'             # 수기조정 {기간: {표기 이름: 금액}}
GOODWILL_JOURNAL_NAMES = {                       # 상역 연결조정분개 회사코드 → 명세 표기
    'KTP': '태림페이퍼', 'PYW': 'PT.YOUNG WON INDONESIA', 'TGQ': 'Tegra, LLC'}
GOODWILL_ORDER = ['태림페이퍼', '세아상역(*)', 'PT.YOUNG WON INDONESIA', 'CENTEXSA.S.A.', '쌍용건설㈜',
                  'S2A', 'Tegra, LLC', '율촌화학 판지사업부',
                  'Swisstex']                    # 출처 없음 — Tegra, LLC 에서 수기조정으로 나눠 넣는 줄


def _goodwill_journal_lines(group_id, period):
    """그룹 연결조정분개(조정·내부거래)의 영업권 → {회사코드: 차변 − 대변}. 대변 회사가 비면 차변 회사로 본다."""
    from consol_schema import get_journal as _gj
    rec = _gj(group_id, period) or {}
    out = {}
    for e in (rec.get('adjustment_entries') or []) + (rec.get('intercompany_entries') or []):
        dco, cco = (str(e.get(k) or '').strip() for k in ('debit_company', 'credit_company'))
        for side, sign, co in (('debit', 1, dco or cco), ('credit', -1, cco or dco)):
            amt = float(e.get(f'{side}_amt') or 0)
            if str(e.get(f'{side}_code') or '').strip() == GOODWILL_CODE and amt:
                out[co] = out.get(co, 0.0) + sign * amt
    return out


def _goodwill_detail(year):
    """영업권 명세 — 출처별 금액을 표기 이름으로 모은다 (원).
      상역 연결조정분개(회사별) / 세아상역(개별) 패키지 = S2A(OracleTB 합병·합산분개) + 세아상역(*) /
      CENTEXSA·Tegra 패키지 / 태림 연결정산표 = 율촌화학 판지사업부 / 글로벌세아 연결조정분개 = 쌍용건설㈜.
    합계는 글로벌세아 연결정산표 영업권과 대조한다. 못 구한 출처는 0 으로 두지 않고 errors 에 적는다."""
    lines, errors = {}, []

    def add(name, amount, source):
        if amount:
            lines.setdefault(name, []).append({'source': source, 'amount': amount})

    groups = {(g.get('name') or '').strip(): g for g in consol_list_groups()}

    def goodwill_row(gname):
        g = groups.get(gname)
        if not g:
            errors.append(f"'{gname}' 연결그룹을 찾을 수 없습니다.")
            return None
        try:
            ctx = _compute_group_internal(g['id'], year)
            if not (ctx.get('files') or []):
                raise RuntimeError('연결 자료가 없습니다.')
            return next((r for r in ctx['result']['rows'] if str(r.get('code') or '').strip() == GOODWILL_CODE), {})
        except Exception as e:  # noqa: BLE001
            errors.append(f'{gname} 연결정산표: {e}')
            return None

    sae, tl, top = (goodwill_row(n) for n in ('상역', '태림', MGMT_GROUP_NAME))
    if '상역' in groups:
        for co, amt in _goodwill_journal_lines(groups['상역']['id'], year).items():
            add(GOODWILL_JOURNAL_NAMES.get(co) or co or '(회사 미지정)', amt, f"상역 연결조정분개 {co or '(회사코드 없음)'}")
            if not co:
                errors.append('상역 연결조정분개에 회사코드가 없는 영업권이 있어 회사별로 나누지 못했습니다.')
    if MGMT_GROUP_NAME in groups:
        for co, amt in _goodwill_journal_lines(groups[MGMT_GROUP_NAME]['id'], year).items():
            add('쌍용건설㈜', amt, f'{MGMT_GROUP_NAME} 연결조정분개 {co}'.strip())
    if tl is not None:
        add('율촌화학 판지사업부', float(tl.get('final') or 0), '태림 연결정산표 최종')
    if sae is not None:
        pk = {_norm_co(k): float(v or 0) for k, v in (sae.get('companies') or {}).items()}
        for name in ('CENTEXSA.S.A.', 'Tegra, LLC'):
            if _norm_co(name) in pk:
                add(name, pk[_norm_co(name)], f'{name} 패키지')
            else:
                errors.append(f'{name} 패키지를 찾을 수 없습니다.')
        own = '세아상역(개별)'
        f = next((f for f in _collect_files_for_year(year) if _norm_co(f.get('company')) == _norm_co(own)), None)
        if f is None or _norm_co(own) not in pk:
            errors.append(f'{own} 패키지를 찾을 수 없습니다.')
        else:
            tb = extract_oracle_tb_code(f.get('path'), GOODWILL_ORACLE_CODE)
            total = pk[_norm_co(own)]
            if tb['error'] or not tb['sheet_found']:
                errors.append(f"{own} OracleTB 시트를 읽지 못해 S2A 를 나누지 못했습니다. {tb['error'] or ''}".strip())
                add('세아상역(*)', total, f'{own} 패키지 (S2A 포함)')
            else:
                rows = ', '.join(f"{x['row']}행" for x in tb['lines'] if x['kind'] == 'entries')
                add('S2A', tb['entries'], f'{own} OracleTB {GOODWILL_ORACLE_CODE} 합병·합산분개 ({rows})')
                add('세아상역(*)', total - tb['entries'], f'{own} 패키지 영업권 {total:,.0f} − S2A')
    order = {n: i for i, n in enumerate(GOODWILL_ORDER)}
    manual = (_load_note_agg_manuals().get(GOODWILL_ADJ_KEY) or {}).get(year) or {}
    # 정해진 회사 줄은 금액이 없어도 보인다 (수기조정으로 옮겨 넣을 수 있게)
    names = sorted(set(GOODWILL_ORDER) | set(lines) | set(manual), key=lambda n: (order.get(n, 99), n))
    rows = []
    for n in names:
        src = lines.get(n) or []
        calc, adj = sum(x['amount'] for x in src), float(manual.get(n) or 0)
        rows.append({'name': n, 'computed': calc, 'adj': adj, 'amount': calc + adj, 'sources': src})
    total = sum(r['amount'] for r in rows)
    consol = float(top.get('final') or 0) if top is not None else None
    return {'year': year, 'rows': rows, 'total': total, 'consol_total': consol,
            'computed_total': sum(r['computed'] for r in rows), 'adj_total': sum(r['adj'] for r in rows),
            'diff': None if consol is None else total - consol, 'errors': errors,
            'scanned': sum(1 for r in rows if r['amount']),
            'notes': ['(*) 세아상역(개별) 패키지 영업권에서 S2A 를 뺀 금액']}


@app.route('/admin/note-aggregate/f2-goodwill')
@require_permission('note.aggregate')
def admin_note_aggregate_f2_goodwill():
    """F2 2. 영업권 명세 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _goodwill_detail(year)
    _attach_l4_excel(agg, year, build_f2_goodwill_excel, 'F2_영업권명세', 'F2-2')
    return jsonify(agg)


@app.route('/admin/note-aggregate/f2-goodwill/net-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_f2_goodwill_net_adj():
    """영업권 명세 수기조정 — {year, values: {표기 이름: 금액}}. 그 기간 값을 통째로 바꾼다 (빈값은 지움).
    재분류용이라 합계가 0 이 아니면 저장하지 않는다."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    values = body.get('values')
    if not isinstance(values, dict):
        return jsonify({'error': '수기조정 값이 올바르지 않습니다.'}), 400
    vals = {}
    for name, raw in values.items():
        if raw in (None, ''):
            continue
        try:
            v = _parse_manual_amount(raw)
        except ValueError:
            v = float('nan')
        if not math.isfinite(v):
            return jsonify({'error': f'{name}: 금액을 숫자로 입력해주세요.'}), 400
        if v:
            vals[name] = v
    if abs(sum(vals.values())) >= 0.5:
        return jsonify({'error': f'수기조정 합계가 0 이 아닙니다 — {sum(vals.values()):,.0f}'}), 400
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        ys = data.setdefault(GOODWILL_ADJ_KEY, {})
        if vals:
            ys[year] = vals
        else:
            ys.pop(year, None)
        if not ys:
            data.pop(GOODWILL_ADJ_KEY, None)
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f"[주석합산 F2-2] 영업권 수기조정 {year} = {vals} ({session.get('username')})", flush=True)
    return jsonify({'ok': True, 'year': year, 'values': vals})


def _fx_aggregate_route(kind):
    cfg = FX_KINDS[kind]
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    import time as _time
    gmap, _order = _company_group_map(year)
    files = [f for f in _collect_files_for_year(year) if _norm_co(f.get('company')) in gmap]
    central_current = _get_current_fx_for_period(year)
    central_prior = _get_prior_fx_for_period(year)

    def _process(f):
        path, company = f.get('path'), f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        if currency == 'KRW':
            prior_spot = avg = spot = 1.0
        else:
            cc = central_current.get(currency) or {}
            cp = central_prior.get(currency) or {}
            spot = cc.get('spot') or ex.get('fx_spot_current') or 0
            avg = cc.get('avg') or ex.get('fx_avg') or 0
            prior_spot = cp.get('spot') or ex.get('fx_spot_prior') or 0
        t0 = _time.time()
        res = extract_f1_ppe(path, cfg['sheet'], sections=cfg['sections'])
        print(f"[주석합산 {cfg['tag']}] {company} - {_time.time() - t0:.1f}초", flush=True)
        return dict(res, company=company, currency=currency, prior_spot=prior_spot, avg=avg, spot=spot)

    valid = [f for f in files if f.get('path') and f.get('company')]
    with ThreadPoolExecutor(max_workers=min(8, max(1, len(valid)))) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    sec_label = {k: l for k, l, _re in cfg['sections']}
    sec_order = [k for k, _l, _re in cfg['sections']]
    all_keys = [k for k, _l in F1_COLS]
    agg_rows, detail, with_data = {}, [], 0
    for co in sorted(per_company, key=lambda c: c['company'] or ''):
        if co.get('error') or not co.get('sheet_found'):
            continue
        lines = [ln for ln in co.get('lines') or [] if any(ln.get(k) for k in all_keys)]
        if not lines:
            continue
        with_data += 1
        ps, av, sp = co['prior_spot'] or 0, co['avg'] or 0, co['spot'] or 0
        for ln in lines:
            d = {'company': co['company'], 'currency': co['currency'], 'section': ln['section'],
                 'section_label': sec_label[ln['section']], 'code': ln['code'], 'name': ln['name'],
                 'prior_spot': ps, 'avg_rate': av, 'spot': sp}
            for k in all_keys:
                d[f'local_{k}'] = ln.get(k) or 0.0
                rate = ps if k == 'beginning' else sp if k == 'ending' else av
                d[f'krw_{k}'] = (ln.get(k) or 0.0) * rate
            d['krw_fx_effect'] = d['krw_ending'] - (d['krw_beginning'] + sum(d[f'krw_{k}'] for k in F1_VAR_KEYS))
            detail.append(d)
            a = agg_rows.setdefault((ln['section'], ln['code']), {'code': ln['code'], 'name': ln['name'],
                                                                  'companies': 0})
            a['companies'] += 1
            for k in all_keys + ['fx_effect']:
                a[f'krw_{k}'] = a.get(f'krw_{k}', 0.0) + d[f'krw_{k}']

    sections = []
    for sk in sec_order:
        rows = [v for (s, _c), v in agg_rows.items() if s == sk]
        rows.sort(key=lambda r: r['code'])
        used = [k for k in all_keys if k in ('beginning', 'ending') or any(abs(r.get(f'krw_{k}') or 0) >= 0.5 for r in rows)]
        total = {f'krw_{k}': sum(r.get(f'krw_{k}') or 0 for r in rows) for k in all_keys + ['fx_effect']}
        sections.append({'key': sk, 'label': sec_label[sk], 'rows': rows, 'total': total,
                         'cols': [[k, l] for k, l in F1_COLS if k in used]})
    errors = [{'company': c['company'], 'reason': c.get('error') or f"{cfg['sheet']} 시트 없음"}
              for c in per_company if c.get('error') or not c.get('sheet_found')]
    agg = {'year': year, 'kind': kind, 'api': cfg['api'], 'sheet_name': cfg['sheet'], 'title': cfg['title'],
           'asset_name': cfg['name'], 'net_title': cfg['net_title'],
           'scanned': len(per_company), 'with_data_count': with_data,
           'sections': sections, 'detail': detail, 'errors': errors,
           'rate_policy': {'beginning': '전기말 spot', 'variance': '당기 avg', 'ending': '당기말 spot',
                           'fx_effect': '기말 - (기초 + 변동분)'}}
    _f1_attach_consol_adj(agg, year, kind)
    agg['net_table'] = f1_net_table(agg.get('sections'),
                                    ((_load_note_agg_manuals().get(cfg['net_adj_key']) or {}).get(year) or {}), kind)
    _attach_l4_excel(agg, year, build_f1_ppe_excel, cfg['excel'], cfg['tag'])
    return jsonify(agg)


def _journal_nets(period):
    """그 기간 모든 연결그룹 연결조정분개(조정·내부거래)의 계정별 차변 − 대변 (KRW).
    반환: ({코드: 금액}, {코드: 계정명}, 분개가 있는 그룹 수)"""
    from consol_schema import get_journal as _gj
    nets, names, n = {}, {}, 0
    if not period:
        return nets, names, 0
    for g in consol_list_groups():
        rec = _gj(g['id'], period) or {}
        ents = (rec.get('adjustment_entries') or []) + (rec.get('intercompany_entries') or [])
        if ents:
            n += 1
        for e in ents:
            for side, sign in (('debit', 1), ('credit', -1)):
                code = str(e.get(f'{side}_code') or '').strip()
                if not code:
                    continue
                nets[code] = nets.get(code, 0.0) + sign * float(e.get(f'{side}_amt') or 0)
                if e.get(f'{side}_name'):
                    names.setdefault(code, str(e.get(f'{side}_name')).strip())
    return nets, names, n


def _f1_sec_of(code, kind='f1'):
    """유형자산 계정코드 → F1 섹션. 12204 9x 감가상각누계액 / 8x 손상차손누계액 / 그 밖 취득가액.
    F2 무형자산: 12305xx → 장부가액(book)."""
    code = str(code or '')
    if kind == 'f2':
        return 'book' if code.startswith('12305') and len(code) >= 7 else None
    if not code.startswith('12204') or len(code) < 7:
        return None
    return 'accum_dep' if code[5] == '9' else 'accum_imp' if code[5] == '8' else 'cost'


def _f1_attach_consol_adj(agg, year, kind='f1'):
    """섹션 합산표 아래 — 계정별 연결조정 / 연결조정 반영 후 (유가증권 증감내역과 같은 규칙).
      기말 = 당기 연결조정분개(모든 그룹, 조정·내부거래)의 그 계정 차변 − 대변
      기초 = 수기값, 없으면 전년 4분기 분개 순액
      취득~기타변동 = 수기값 (없으면 0)
      환율변동효과 = 기말 − (기초 + 변동 합)  ← 자동
    계정은 코드로 섹션을 정한다 (_f1_sec_of) — 손상차손 표의 토지·건설중인자산 자리 코드는 취득가액으로.
    수기값: note_aggregate_manuals.json 의 f1_ppe_adj[year][섹션][코드] = {항목: 금액}"""
    nets, jnames, _n = _journal_nets(year)
    prior = cf_prior_year_4q(year)
    pnets, pnames, pn = _journal_nets(prior)
    manual_all = ((_load_note_agg_manuals().get(FX_KINDS[kind]['adj_key']) or {}).get(year) or {})
    all_keys = [k for k, _l in F1_COLS]
    for sec in agg.get('sections') or []:
        sk = sec['key']
        manual = manual_all.get(sk) or {}
        base = {r['code']: r for r in sec.get('rows') or []}
        codes = set(base) | {c for c in list(nets) + list(pnets) + list(manual) if _f1_sec_of(c, kind) == sk}
        adj_rows, after_rows = [], []
        for code in sorted(codes):
            m = {k: float(v) for k, v in (manual.get(code) or {}).items() if v is not None}
            mine = _f1_sec_of(code, kind) == sk
            closing = nets.get(code, 0.0) if mine else 0.0
            if 'beginning' in m:
                opening, src = m['beginning'], '수기'
            else:
                opening = pnets.get(code, 0.0) if mine else 0.0
                src = f'{prior} 분개' if pn else '전기 분개 없음'
            a = {'code': code, 'name': (base.get(code) or {}).get('name') or jnames.get(code) or pnames.get(code) or '',
                 'manual': m, 'opening_source': src, 'krw_beginning': opening, 'krw_ending': closing}
            for k in F1_VAR_KEYS:
                a[f'krw_{k}'] = m.get(k, 0.0)
            a['krw_fx_effect'] = closing - (opening + sum(a[f'krw_{k}'] for k in F1_VAR_KEYS))
            b = base.get(code) or {}
            if not b and not any(abs(a[f'krw_{k}']) >= 0.5 for k in all_keys + ['fx_effect']) and not m:
                continue
            adj_rows.append(a)
            after_rows.append(dict({'code': code, 'name': a['name']},
                                   **{f'krw_{k}': (b.get(f'krw_{k}') or 0.0) + a[f'krw_{k}']
                                      for k in all_keys + ['fx_effect']}))
        for code, b in base.items():                    # 조정이 없어 빠진 계정도 반영 후 표에는 둔다
            if not any(r['code'] == code for r in after_rows):
                after_rows.append(dict(b))
        after_rows.sort(key=lambda r: r['code'])
        tot = lambda rows: {f'krw_{k}': sum(r.get(f'krw_{k}') or 0 for r in rows) for k in all_keys + ['fx_effect']}
        sec['adj_rows'], sec['adj_total'] = adj_rows, tot(adj_rows)
        sec['after_rows'], sec['after_total'] = after_rows, tot(after_rows)
        used = {k for k, _l in sec['cols']}
        extra = {k for k in F1_VAR_KEYS if any(abs(r.get(f'krw_{k}') or 0) >= 0.5 for r in adj_rows)}
        sec['cols'] = [[k, l] for k, l in F1_COLS if k in used or k in extra]
    agg['consol_adj_info'] = {'prior_period': prior, 'prior_has_journal': bool(pn)}


def _parse_manual_amount(raw):
    """주석 수기 금액 입력 → float. 쉼표 무시, (1,234) 처럼 괄호로 감싼 숫자는 음수.
    숫자가 아니면 ValueError."""
    t = str(raw).replace(',', '').replace(' ', '').strip()
    neg = False
    if len(t) >= 2 and t[0] in '(（' and t[-1] in ')）':
        t, neg = t[1:-1].strip(), True
    v = float(t)
    return -abs(v) if neg else v


@app.route('/admin/note-aggregate/f2-intangible/manual-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_f2_intangible_manual_adj():
    return _fx_manual_adj('f2')


@app.route('/admin/note-aggregate/f1-ppe/manual-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_f1_ppe_manual_adj():
    return _fx_manual_adj('f1')


def _fx_manual_adj(kind):
    """F1 유형자산 변동 연결조정 수기 입력 — {year, section, values: {코드: {beginning, acquisition, ...}}}.
    그 섹션의 수기값을 통째로 바꾼다 (빈값은 지움 — 기초는 전기 분개, 나머지는 0 으로 돌아감).
    환율변동효과·기말은 입력받지 않는다."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    sec = (body.get('section') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    cfg = FX_KINDS[kind]
    if sec not in {k for k, _l, _r in cfg['sections']}:
        return jsonify({'error': '구분이 올바르지 않습니다.'}), 400
    allowed = ['beginning'] + list(F1_VAR_KEYS)
    vals = {}
    for code, kv in (body.get('values') or {}).items():
        code = str(code).strip()
        if not code.isdigit():
            return jsonify({'error': f'계정코드가 올바르지 않습니다: {code}'}), 400
        row = {}
        for k, raw in (kv or {}).items():
            if k not in allowed or raw in (None, ''):
                continue
            try:
                row[k] = _parse_manual_amount(raw)
            except ValueError:
                return jsonify({'error': f'{code} {k}: 금액을 숫자로 입력해주세요.'}), 400
        if row:
            vals[code] = row
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        ys = data.setdefault(cfg['adj_key'], {}).setdefault(year, {})
        if vals:
            ys[sec] = vals
        else:
            ys.pop(sec, None)
        if not ys:
            data[cfg['adj_key']].pop(year, None)
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f"[주석합산 {cfg['tag']}] 연결조정 수기 {year} {sec} = {vals} ({session.get('username')})", flush=True)
    return jsonify({'ok': True, 'year': year, 'section': sec, 'values': vals})


@app.route('/admin/note-aggregate/f2-intangible/net-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_f2_intangible_net_adj():
    return _fx_net_adj('f2')


@app.route('/admin/note-aggregate/f1-ppe/net-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_f1_ppe_net_adj():
    return _fx_net_adj('f1')


def _fx_net_adj(kind):
    """F1 순액 변동표 수기조정 — {year, values: {줄키: {land|building|machinery|other: 금액}}}.
    그 기간 값을 통째로 바꾼다 (빈값은 지움). 자산 구분별 수기조정 합계가 0 이 아니면 저장하지 않는다."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    cfg = FX_KINDS[kind]
    cats = {k for k, _l in cfg['net_cats']}
    vals = {}
    for rk, kv in (body.get('values') or {}).items():
        if rk not in F1_NET_ADJ_KEYS:
            return jsonify({'error': f'조정할 수 없는 줄입니다: {rk}'}), 400
        row = {}
        for cat, raw in (kv or {}).items():
            if cat not in cats:
                return jsonify({'error': f'자산 구분이 올바르지 않습니다: {cat}'}), 400
            if raw in (None, ''):
                continue
            try:
                v = _parse_manual_amount(raw)
            except ValueError:
                return jsonify({'error': f'{rk} {cat}: 금액을 숫자로 입력해주세요.'}), 400
            if v:
                row[cat] = v
        if row:
            vals[rk] = row
    labels = dict(cfg['net_cats'])
    bad = [f"{labels[c]} {sum((vals.get(rk) or {}).get(c, 0) for rk in vals):,.0f}"
           for c in labels if abs(sum((vals.get(rk) or {}).get(c, 0) for rk in vals)) >= 0.5]
    if bad:
        return jsonify({'error': '수기조정 합계가 0 이 아닙니다 — ' + ', '.join(bad)}), 400
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        ys = data.setdefault(cfg['net_adj_key'], {})
        if vals:
            ys[year] = vals
        else:
            ys.pop(year, None)
        if not ys:
            data.pop(cfg['net_adj_key'], None)
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f"[주석합산 {cfg['tag']}] 순액표 수기조정 {year} = {vals} ({session.get('username')})", flush=True)
    return jsonify({'ok': True, 'year': year, 'values': vals})


@app.route('/admin/note-aggregate/a7-equity-method')
@require_permission('note.aggregate')
def admin_note_aggregate_a7_equity_method():
    """A7 1. 지분법투자주식 명세 합산 JSON."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_a7_equity_method(path)
        dt = _time.time() - t0
        print(f'[주석합산 A7] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'rows': result.get('rows') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    by_cur = {}
    grand_cost_krw = 0.0
    grand_net_krw = 0.0
    grand_book_krw = 0.0
    with_data_count = 0
    subsidiary_count = 0
    other_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        co_rows = co.get('rows') or []
        if not co_rows:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co_rows:
            cost = row.get('acquisition_cost') or 0
            net = row.get('net_asset_value') or 0
            book = row.get('book_value') or 0
            cost_krw = cost * spot if spot else 0
            net_krw  = net * spot if spot else 0
            book_krw = book * spot if spot else 0
            type_key = row.get('type') or ''
            if type_key == 'subsidiary':
                subsidiary_count += 1
            elif type_key == 'other':
                other_count += 1
            rows_out.append({
                'company':         co['company'],
                'type':            type_key,
                'type_label':      _A7_TYPE_LABELS.get(type_key, type_key),
                'investee':        row.get('investee') or '',
                'ownership_pct':   row.get('ownership_pct'),
                'currency':        cur,
                'spot':            spot,
                'local_cost':      cost,
                'local_net_asset': net,
                'local_book':      book,
                'krw_cost':        cost_krw,
                'krw_net_asset':   net_krw,
                'krw_book':        book_krw,
            })
            grand_cost_krw += cost_krw
            grand_net_krw  += net_krw
            grand_book_krw += book_krw
            t = by_cur.setdefault(cur, {
                'cost': 0.0, 'net_asset': 0.0, 'book': 0.0,
                'krw_cost': 0.0, 'krw_net_asset': 0.0, 'krw_book': 0.0,
            })
            t['cost']          += cost
            t['net_asset']     += net
            t['book']          += book
            t['krw_cost']      += cost_krw
            t['krw_net_asset'] += net_krw
            t['krw_book']      += book_krw

    # 회사 → 종류(종속 우선) → 회사명 정렬
    type_order = {'subsidiary': 0, 'other': 1}
    rows_out.sort(key=lambda r: (r['company'] or '',
                                 type_order.get(r['type'], 9),
                                 r['investee'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg_data = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'subsidiary_count': subsidiary_count,
        'other_count': other_count,
        'rows': rows_out,
        'grand_cost_krw':       grand_cost_krw,
        'grand_net_asset_krw':  grand_net_krw,
        'grand_book_krw':       grand_book_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'A7 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg_data, year, build_a7_equity_method_excel,
                     'A7_지분법투자주식', 'A7')
    return jsonify(agg_data)


def _aggregate_l2_balance(year, extractor, log_tag, rate_type='spot'):
    """L2 1번/2번 (장기차입금/사채) 회사별 추출 + KRW 환산.

    rate_type='spot' (재무상태표 성격) 기본값.
    """
    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        if rate_type == 'avg':
            rate = (central_current.get(currency) or {}).get('avg') \
                   or ex.get('fx_avg') or (1.0 if currency == 'KRW' else None)
        else:
            rate = (central_current.get(currency) or {}).get('spot') \
                   or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extractor(path)
        dt = _time.time() - t0
        print(f'[주석합산 {log_tag}] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': rate,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'rows': result.get('rows') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    by_cur = {}
    grand_current_krw = 0.0
    grand_non_current_krw = 0.0
    grand_total_krw = 0.0
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        co_rows = co.get('rows') or []
        if not co_rows:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co_rows:
            cur_local = row.get('current') or 0
            ncur_local = row.get('non_current') or 0
            tot_local = row.get('total') or 0
            cur_krw = cur_local * spot if spot else 0
            ncur_krw = ncur_local * spot if spot else 0
            tot_krw = tot_local * spot if spot else 0
            rows_out.append({
                'company':           co['company'],
                'type1':             row.get('type1') or '',
                'type2':             row.get('type2') or '',
                'rate':              row.get('rate'),
                'currency':          cur,
                'spot':              spot,
                'local_current':     cur_local,
                'local_non_current': ncur_local,
                'local_total':       tot_local,
                'krw_current':       cur_krw,
                'krw_non_current':   ncur_krw,
                'krw_total':         tot_krw,
            })
            grand_current_krw += cur_krw
            grand_non_current_krw += ncur_krw
            grand_total_krw += tot_krw
            t = by_cur.setdefault(cur, {
                'current': 0.0, 'non_current': 0.0, 'total': 0.0,
                'krw_current': 0.0, 'krw_non_current': 0.0, 'krw_total': 0.0,
            })
            t['current']         += cur_local
            t['non_current']     += ncur_local
            t['total']           += tot_local
            t['krw_current']     += cur_krw
            t['krw_non_current'] += ncur_krw
            t['krw_total']       += tot_krw

    rows_out.sort(key=lambda r: (r['company'] or '', r['type1'] or '',
                                 r['type2'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    return {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'grand_current_krw':     grand_current_krw,
        'grand_non_current_krw': grand_non_current_krw,
        'grand_total_krw':       grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L2 시트 없음'} for r in errors],
    }


@app.route('/admin/note-aggregate/l2-long-term-borrowings')
@require_permission('note.aggregate')
def admin_note_aggregate_l2_long_term_borrowings():
    """L2 1. 장기차입금 (유동성 포함) 합산."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_l2_balance(year, extract_l2_long_term_borrowings, 'L2-1')
    _attach_l4_excel(agg, year, build_l2_long_term_borrowings_excel,
                     'L2_장기차입금', 'L2-1')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l2-debentures')
@require_permission('note.aggregate')
def admin_note_aggregate_l2_debentures():
    """L2 2. 사채 (유동성 사채 포함) 합산."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _aggregate_l2_balance(year, extract_l2_debentures, 'L2-2')
    _attach_l4_excel(agg, year, build_l2_debentures_excel,
                     'L2_사채', 'L2-2')
    return jsonify(agg)


def _mgmt_report_rows(year, stmt):
    """글로벌세아 보고용 재무제표(BS/PL) 줄 목록 — 주석합산 합계를 재무제표에 맞출 때 쓴다."""
    g = next((g for g in consol_list_groups() if (g.get('name') or '').strip() == MGMT_GROUP_NAME), None)
    if not g:
        raise RuntimeError(f"'{MGMT_GROUP_NAME}' 연결그룹을 찾을 수 없습니다.")
    ctx, pp, pctx, pm = _report_prepare_ctx(g['id'], year)
    if not (ctx.get('files') or []):
        raise RuntimeError(f'{year} 연결 자료가 없습니다.')
    return _compute_report_fs(g['id'], year, stmt, ctx=ctx, prior_period=pp, prior_ctx=pctx, prior_mode=pm)['rows']


def _l2_maturity_fs(year):
    """만기 분석 합계표의 제3자 1년 미만 금액으로 쓸 글로벌세아 보고용 재무상태표 유동 미지급금·미지급비용 (원).
    반환: ({계정: 금액}, 오류 문구 또는 None)"""
    try:
        rows = _mgmt_report_rows(year, 'BS')
        fs = {}
        for name in L2_MATURITY_FS_ACCOUNTS:
            r = next((r for r in rows if r.get('kind') == 'detail' and (r.get('name') or '').strip() == name), None)
            if r is None:
                raise RuntimeError(f"재무상태표에서 '{name}' 줄을 찾을 수 없습니다.")
            fs[name] = float(r.get('cur') or 0)
        return fs, None
    except Exception as e:  # noqa: BLE001
        print(f'[주석합산 L2-3] 재무상태표 금액 실패: {e}', flush=True)
        return {}, str(e)


@app.route('/admin/note-aggregate/l2-maturity-analysis')
@require_permission('note.aggregate')
def admin_note_aggregate_l2_maturity():
    """L2 3. 부채성 금융상품의 만기 분석 합산.

    재무상태표 성격(B/S) — spot 환율 사용.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l2_maturity_analysis(path)
        dt = _time.time() - t0
        print(f'[주석합산 L2-3] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'rows': result.get('rows') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    interval_keys = ['within_1y', 'within_2y', 'within_5y', 'over_5y', 'total']
    rows_out = []
    by_cur = {}
    totals_krw = {k: 0.0 for k in interval_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        co_rows = co.get('rows') or []
        if not co_rows:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co_rows:
            out = {
                'company':        co['company'],
                'account':        row.get('account') or '',
                'creditor_type':  row.get('creditor_type') or '',
                'currency':       cur,
                'spot':           spot,
            }
            for k in interval_keys:
                local = row.get(k) or 0
                krw = local * spot if spot else 0
                out[f'local_{k}'] = local
                out[f'krw_{k}']   = krw
                totals_krw[k] += krw
                t = by_cur.setdefault(cur, {})
                t.setdefault(k, 0.0); t.setdefault(f'krw_{k}', 0.0)
                t[k] += local
                t[f'krw_{k}'] += krw
            rows_out.append(out)

    rows_out.sort(key=lambda r: (r['company'] or '', r['account'] or '',
                                 r['creditor_type'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    fs, fs_error = _l2_maturity_fs(year) if rows_out else ({}, None)
    account_totals, account_notes = l2_maturity_account_totals(rows_out, fs, fs_error)
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'krw_within_1y': totals_krw['within_1y'],
        'krw_within_2y': totals_krw['within_2y'],
        'krw_within_5y': totals_krw['within_5y'],
        'krw_over_5y':   totals_krw['over_5y'],
        'krw_total':     totals_krw['total'],
        'account_totals': account_totals,
        'account_notes': account_notes,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L2 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_l2_maturity_excel,
                     'L2_만기분석', 'L2-3')
    return jsonify(agg)


def _company_group_map(period):
    """{norm_company: 연결그룹명} 매핑 + 그룹 표시순서 리스트 반환.

    consol_schema의 연결그룹 정의에서 해당 period에 멤버인 직속 회사를 매핑.
    """
    from consol_schema import (list_groups as _list_groups,
                               effective_companies as _eff)
    gmap = {}
    order = []
    for g in _list_groups():
        name = (g.get('name') or '').strip() or '(이름없음)'
        if name not in order:
            order.append(name)
        try:
            members = _eff(g, period)
        except Exception:
            members = g.get('companies') or []
        for co in members:
            gmap[_norm_co(co)] = name
    return gmap, order


def _build_group_subtotals(period, rows, item_keys):
    """회사별 rows(krw_<key> 포함)를 연결그룹별 KRW 소계로 집계.

    반환: [{'group','company_count','krw':{item:val}}] — 그룹 정의 순서,
          그룹 미지정 회사는 '(그룹 미지정)' 버킷으로 맨 뒤.
    """
    gmap, order = _company_group_map(period)
    UNASSIGNED = '(그룹 미지정)'
    acc = {}
    for r in rows:
        gname = gmap.get(_norm_co(r.get('company'))) or UNASSIGNED
        e = acc.setdefault(gname, {'companies': set(),
                                   'krw': {k: 0.0 for k in item_keys}})
        e['companies'].add(r.get('company'))
        for k in item_keys:
            e['krw'][k] += r.get(f'krw_{k}') or 0
    ordered = [g for g in order if g in acc]
    if UNASSIGNED in acc:
        ordered.append(UNASSIGNED)
    return [{'group': g, 'company_count': len(acc[g]['companies']),
             'krw': acc[g]['krw']} for g in ordered]


# 주석합산 L3-1(확정급여채무) 대상 = IFRS 적용 회사: 태림 연결그룹 전체 + 쌍용건설·인디에프.
# 해외 자회사 등이 L3-1 시트에 입력해도 합산하지 않는다.
L31_GROUP = '태림'
L31_COMPANIES = ('쌍용건설', '인디에프')             # 회사명이 이 문구로 시작


def _l31_files(year):
    """L3-1 합산 대상 회사의 패키지 파일만."""
    gmap, _order = _company_group_map(year)
    heads = tuple(_norm_co(x) for x in L31_COMPANIES)
    return [f for f in _collect_files_for_year(year)
            if gmap.get(_norm_co(f.get('company'))) == L31_GROUP
            or _norm_co(f.get('company')).startswith(heads)]


def _l3_process_pivot(year, extractor, item_keys, log_tag, rate_type='spot',
                      with_groups=False, files=None):
    """L3 1/2번 (항목별 단일 금액 피벗) 회사별 추출 + 합산.

    with_groups=True 이면 결과에 'group_subtotals'(연결그룹별 KRW 소계) 포함.
    files: 합산할 패키지 (기본: 그 기간 전체)
    """
    if files is None:
        files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        if rate_type == 'avg':
            rate = (central_current.get(currency) or {}).get('avg') \
                   or ex.get('fx_avg') or (1.0 if currency == 'KRW' else None)
        else:
            rate = (central_current.get(currency) or {}).get('spot') \
                   or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extractor(path)
        dt = _time.time() - t0
        print(f'[주석합산 {log_tag}] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': rate,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {}}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    by_cur = {}
    totals_krw = {k: 0.0 for k in item_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        if not any(v not in (None, 0) for v in items.values()):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        out = {'company': co['company'], 'currency': cur, 'spot': spot}
        for k in item_keys:
            local = items.get(k) or 0
            krw = local * spot if spot else 0
            out[f'local_{k}'] = local
            out[f'krw_{k}']   = krw
            totals_krw[k] += krw
            t = by_cur.setdefault(cur, {})
            t.setdefault(f'local_{k}', 0.0); t.setdefault(f'krw_{k}', 0.0)
            t[f'local_{k}'] += local
            t[f'krw_{k}']   += krw
        rows_out.append(out)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    result = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_by_item_krw': totals_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3 시트 없음'} for r in errors],
    }
    if with_groups:
        result['group_subtotals'] = _build_group_subtotals(
            year, rows_out, item_keys)
    return result


def _l3_process_with_fx_effect(year, extractor, var_keys, log_tag, consolidated_only=False):
    """L3 1번/2번 공통: 항목별 환율(기초=전기말 spot / 변동=avg / 기말=당기말 spot)
    + 환율변동효과 계산.

    var_keys: 변동 항목 키 리스트 (기초/기말 제외, avg 환율 적용 대상)
    consolidated_only: True 면 그 기간 연결그룹(연결정산표)에 들어 있는 회사 패키지만
    """
    files = _collect_files_for_year(year)
    if consolidated_only:
        gmap, _order = _company_group_map(year)
        files = [f for f in files if _norm_co(f.get('company')) in gmap]
    import time as _time
    central_current = _get_current_fx_for_period(year)
    central_prior   = _get_prior_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        if currency == 'KRW':
            prior_spot = 1.0; avg = 1.0; spot = 1.0
        else:
            cc = central_current.get(currency) or {}
            cp = central_prior.get(currency) or {}
            spot       = cc.get('spot') or ex.get('fx_spot_current') or 0
            avg        = cc.get('avg')  or ex.get('fx_avg') or 0
            prior_spot = cp.get('spot') or ex.get('fx_spot_prior') or 0
        t0 = _time.time()
        result = extractor(path)
        dt = _time.time() - t0
        print(f'[주석합산 {log_tag}] {company} - {dt:.1f}초 '
              f'(prior={prior_spot}, avg={avg}, spot={spot})', flush=True)
        return {'company': company, 'currency': currency,
                'prior_spot': prior_spot, 'avg': avg, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {}}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    totals_krw = {k: 0.0 for k in (['beginning', 'ending'] + var_keys
                                   + ['fx_effect'])}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        if not any(v not in (None, 0) for v in items.values()):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        prior_spot = co.get('prior_spot') or 0
        avg        = co.get('avg') or 0
        spot       = co.get('spot') or 0

        out = {'company': co['company'], 'currency': cur,
               'prior_spot': prior_spot, 'avg_rate': avg, 'spot': spot}

        beg_local = items.get('beginning') or 0
        end_local = items.get('ending') or 0
        beg_krw = beg_local * prior_spot
        end_krw = end_local * spot
        out['local_beginning'] = beg_local
        out['krw_beginning']   = beg_krw
        out['local_ending']    = end_local
        out['krw_ending']      = end_krw
        totals_krw['beginning'] += beg_krw
        totals_krw['ending']    += end_krw

        var_krw_sum = 0.0
        for k in var_keys:
            local = items.get(k) or 0
            krw = local * avg
            out[f'local_{k}'] = local
            out[f'krw_{k}']   = krw
            totals_krw[k] += krw
            var_krw_sum += krw

        fx_effect = end_krw - (beg_krw + var_krw_sum)
        out['krw_fx_effect'] = fx_effect
        totals_krw['fx_effect'] += fx_effect

        rows_out.append(out)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    return {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_by_item_krw': totals_krw,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3 시트 없음'} for r in errors],
        'rate_policy': {
            'beginning': '전기말 spot',
            'variance':  '당기 avg',
            'ending':    '당기말 spot',
            'fx_effect': '기말 - (기초 + 변동분)',
        },
    }


@app.route('/admin/note-aggregate/l3-severance')
@require_permission('note.aggregate')
def admin_note_aggregate_l3_severance():
    """L3 1. 퇴직급여충당부채의 변동.

    환율: 기초=전기말 spot / 변동(설정~기타증감)=avg / 기말=당기말 spot.
    환율변동효과 = 기말 - (기초 + Σ 변동분).
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    var_keys = ['provision', 'payment', 'transfer',
                'business_combination', 'others']
    agg = _l3_process_with_fx_effect(
        year, extract_l3_severance_provision, var_keys, 'L3-1')
    _attach_l4_excel(agg, year, build_l3_severance_excel,
                     'L3_퇴직급여충당부채', 'L3-1')
    return jsonify(agg)


@app.route('/admin/note-aggregate/a2-securities-roll')
@require_permission('note.aggregate')
def admin_note_aggregate_a2_securities_roll():
    """A2 2. 유가증권 증감내역 — 연결정산표에 포함되는 회사 패키지의 WCF 시트 A열 1210102(매도가능증권) 행.

    기초 + 취득 − 처분(처분금액 ∓ 처분손익) + 평가(비현금흐름) + 손상 + 사업결합 + 기타(차이) = 기말.
    환율: 기초=전기말 spot / 변동=avg / 기말=당기말 spot, 환율변동효과 = 기말 − (기초 + Σ 변동).
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    agg = _l3_process_with_fx_effect(year, extract_a2_securities_roll, A2_ROLL_KEYS, 'A2-2',
                                     consolidated_only=True)
    for e in agg.get('errors') or []:
        if e.get('reason') == 'L3 시트 없음':
            e['reason'] = 'WCF 시트 없음'
    _a2_roll_attach_consol_adj(agg, year)
    _attach_l4_excel(agg, year, build_a2_securities_roll_excel, 'A2_유가증권증감', 'A2-2')
    return jsonify(agg)


@app.route('/admin/note-aggregate/a3-ip-roll')
@require_permission('note.aggregate')
def admin_note_aggregate_a3_ip_roll():
    """A3 4. 투자부동산 증감내역 — 연결정산표에 포함되는 회사 패키지의 WCF 시트 투자부동산 행.
    토지(1210301) · 건물(1210302 + 1210391 상각누계) 을 회사별 두 줄로 보여준다.
    기초 + 취득 − 처분 + 공정가치 변동 + 대체 − 상각 + 손상 + 사업결합 + 기타(차이) = 기말.
    환율: 기초=전기말 spot / 변동=avg / 기말=당기말 spot, 환율변동효과 = 기말 − (기초 + Σ 변동)."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    cache = {}

    def ext_for(cat):
        def f(path):
            r = cache.get(path)
            if r is None:
                r = cache[path] = extract_a3_ip_roll(path)
            return {'sheet_found': r.get('sheet_found'), 'error': r.get('error'),
                    'items': (r.get('cats') or {}).get(cat) or {}}
        return f

    parts = [(cat, label, _l3_process_with_fx_effect(year, ext_for(cat), A3_IP_ROLL_KEYS,
                                                     f'A3-4 {label}', consolidated_only=True))
             for cat, label in A3_IP_ROLL_CATS]
    agg = dict(parts[0][2])
    order = {cat: i for i, (cat, _l) in enumerate(A3_IP_ROLL_CATS)}
    rows, totals, cat_totals = [], {}, []
    for cat, label, a in parts:
        for r in a.get('rows') or []:
            rows.append(dict(r, company_name=r['company'], category=label,
                             company=f"{r['company']} · {label}", _o=order[cat]))
        t = a.get('totals_by_item_krw') or {}
        cat_totals.append(dict(t, label=label))
        for k, v in t.items():
            totals[k] = totals.get(k, 0.0) + (v or 0)
    rows.sort(key=lambda r: (r['company_name'] or '', r['_o']))
    for r in rows:
        r.pop('_o', None)
    agg['rows'] = rows
    agg['totals_by_item_krw'] = totals
    agg['with_data_count'] = len({r['company_name'] for r in rows})
    agg['cat_totals'] = cat_totals
    _a3_ip_attach_consol_adj(agg, year)
    for e in agg.get('errors') or []:
        if e.get('reason') == 'L3 시트 없음':
            e['reason'] = 'WCF 시트 없음'
    _attach_l4_excel(agg, year, build_a3_ip_roll_excel, 'A3_투자부동산증감', 'A3-4')
    return jsonify(agg)


def _a3_ip_manual_adj(year):
    """{구분: {항목: 금액}} — 투자부동산 증감내역 연결조정 줄 수기값 (구분 = land / building)."""
    data = _load_note_agg_manuals()
    out = {}
    for cat, vals in ((data.get('a3_ip_roll_adj') or {}).get(year) or {}).items():
        out[cat] = {k: float(v) for k, v in (vals or {}).items() if v is not None}
    return out


def _a3_ip_attach_consol_adj(agg, year):
    """토지·건물 합계 아래 — 구분별 연결조정 / 연결조정 반영 후 (유가증권 증감내역과 같은 규칙).
      기말 = 당기 연결조정분개(모든 그룹, 조정·내부거래)의 구분 계정 차변 − 대변
             (토지 1210301 / 건물 1210302 + 1210391 상각누계)
      기초 = 수기값, 없으면 전년 4분기 분개 순액
      취득~기타 = 수기값 (없으면 0)
      환율변동효과 = 기말 − (기초 + 변동 합)  ← 자동"""
    prior = cf_prior_year_4q(year)
    manual_all = _a3_ip_manual_adj(year)
    keys = ['beginning', 'ending', 'fx_effect'] + list(A3_IP_ROLL_KEYS)
    by_label = {c['label']: c for c in agg.get('cat_totals') or []}
    cats, adj_total = [], dict.fromkeys(keys, 0.0)
    for cat, label in A3_IP_ROLL_CATS:
        codes = A3_IP_ROLL_CODES[cat]
        closing = sum(_journal_code_net(year, c)[0] for c in codes)
        manual = manual_all.get(cat) or {}
        if 'beginning' in manual:
            opening, src = manual['beginning'], '수기'
        else:
            pn, opening = 0, 0.0
            for c in codes:
                v, n = _journal_code_net(prior, c) if prior else (0.0, 0)
                opening += v
                pn = max(pn, n)
            src = f'{prior} 연결조정분개' if pn else '없음 (전기 분개 없음 — 수기 입력 필요)'
        adj = {'beginning': opening, 'ending': closing}
        for k in A3_IP_ROLL_KEYS:
            adj[k] = manual.get(k, 0.0)
        adj['fx_effect'] = closing - (opening + sum(adj[k] for k in A3_IP_ROLL_KEYS))
        tot = by_label.get(label) or {}
        adjusted = {k: (tot.get(k) or 0) + adj.get(k, 0.0) for k in keys}
        for k in keys:
            adj_total[k] += adjusted[k]
        cats.append({'cat': cat, 'label': label, 'code': ' + '.join(codes), 'prior_period': prior,
                     'opening_source': src, 'manual': manual, 'krw': adj, 'adjusted_krw': adjusted})
    agg['consol_adj_cats'] = cats
    agg['adjusted_total_krw'] = adj_total

    def xrow(name, vals):
        return dict({'company': name, 'currency': ''}, **{f'krw_{k}': v for k, v in vals.items() if k in keys})
    # 엑셀·통합엑셀용 회사별 명세 아래 줄
    agg['extra_rows'] = ([xrow(f"{c['label']} 합계", c) for c in agg.get('cat_totals') or []]
                         + [xrow(f"{c['label']} 연결조정", c['krw']) for c in cats]
                         + [xrow(f"{c['label']} 연결조정 반영 후", c['adjusted_krw']) for c in cats]
                         + [xrow('합계 연결조정 반영 후', adj_total)])


@app.route('/admin/note-aggregate/a3-ip-roll/manual-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_a3_ip_manual_adj():
    """투자부동산 증감내역 연결조정 줄 수기 입력 — {year, cat: land|building, values: {beginning, acquisition, ...}}.
    그 구분의 값을 통째로 바꾼다. 빈값인 항목은 지운다 (기초는 전기 분개, 나머지는 0 으로 돌아감).
    환율변동효과·기말은 입력받지 않는다."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    cat = (body.get('cat') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if cat not in dict(A3_IP_ROLL_CATS):
        return jsonify({'error': '구분(토지/건물)이 올바르지 않습니다.'}), 400
    allowed = ['beginning'] + list(A3_IP_ROLL_KEYS)
    vals = {}
    for k, raw in (body.get('values') or {}).items():
        if k not in allowed or raw in (None, ''):
            continue
        try:
            vals[k] = _parse_manual_amount(raw)
        except ValueError:
            return jsonify({'error': f'{k}: 금액을 숫자로 입력해주세요.'}), 400
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        sec = data.setdefault('a3_ip_roll_adj', {}).setdefault(year, {})
        if vals:
            sec[cat] = vals
        else:
            sec.pop(cat, None)
        if not sec:
            data['a3_ip_roll_adj'].pop(year, None)
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f'[주석합산 A3-4] 연결조정 수기 {year} {cat} = {vals} ({session.get("username")})', flush=True)
    return jsonify({'ok': True, 'year': year, 'cat': cat, 'values': vals})


NOTE_AGG_MANUALS_FILE = Path('note_aggregate_manuals.json')


def _load_note_agg_manuals():
    try:
        with open(NOTE_AGG_MANUALS_FILE, encoding='utf-8') as fp:
            return json.load(fp) or {}
    except FileNotFoundError:
        return {}
    except Exception:
        return {}


def _journal_code_net(period, code):
    """그 기간 모든 연결그룹 연결조정분개(조정·내부거래)에서 계정 code 의 차변 − 대변 (KRW).
    반환: (금액, 분개가 있는 그룹 수)"""
    from consol_schema import get_journal as _gj
    total, n = 0.0, 0
    for g in consol_list_groups():
        rec = _gj(g['id'], period) or {}
        ents = (rec.get('adjustment_entries') or []) + (rec.get('intercompany_entries') or [])
        if ents:
            n += 1
        for e in ents:
            if str(e.get('debit_code') or '').strip() == code:
                total += float(e.get('debit_amt') or 0)
            if str(e.get('credit_code') or '').strip() == code:
                total -= float(e.get('credit_amt') or 0)
    return total, n


def _a2_roll_manual_adj(year):
    """{항목: 금액} — 유가증권 증감내역 연결조정 줄 수기값 (기초·취득·처분·평가·손상·사업결합·기타)."""
    data = _load_note_agg_manuals()
    out = dict((data.get('a2_roll_adj') or {}).get(year) or {})
    legacy = (data.get('a2_roll_opening_adj') or {}).get(year)      # 예전 기초만 입력하던 형식
    if 'beginning' not in out and legacy is not None:
        out['beginning'] = legacy
    return {k: float(v) for k, v in out.items() if v is not None}


def _a2_roll_attach_consol_adj(agg, year):
    """합계 아래 두 줄 — 연결조정 / 연결조정 반영 후.
      기말 = 당기 연결조정분개(모든 그룹, 조정·내부거래)의 1210102 차변 − 대변
      기초 = 수기값, 없으면 전년 4분기 분개 순액
      취득~기타 = 수기값 (없으면 0)
      환율변동효과 = 기말 − (기초 + 변동 합)  ← 자동"""
    closing, _n = _journal_code_net(year, A2_ROLL_CODE)
    prior = cf_prior_year_4q(year)
    manual = _a2_roll_manual_adj(year)
    if 'beginning' in manual:
        opening, src = manual['beginning'], '수기'
    else:
        opening, pn = _journal_code_net(prior, A2_ROLL_CODE) if prior else (0.0, 0)
        src = f'{prior} 연결조정분개' if pn else '없음 (전기 분개 없음 — 수기 입력 필요)'
    adj = {'beginning': opening, 'ending': closing}
    for k in A2_ROLL_KEYS:
        adj[k] = manual.get(k, 0.0)
    adj['fx_effect'] = closing - (opening + sum(adj[k] for k in A2_ROLL_KEYS))
    tot = agg.get('totals_by_item_krw') or {}
    adjusted = {k: (tot.get(k) or 0) + adj.get(k, 0.0)
                for k in ['beginning', 'ending', 'fx_effect'] + list(A2_ROLL_KEYS)}
    agg['consol_adj'] = {'code': A2_ROLL_CODE, 'prior_period': prior, 'opening_source': src,
                         'manual': manual, 'krw': adj, 'adjusted_krw': adjusted}
    # 엑셀·통합엑셀용 합계 아래 줄
    agg['extra_rows'] = [
        dict({'company': '연결조정', 'currency': ''}, **{f'krw_{k}': v for k, v in adj.items()}),
        dict({'company': '연결조정 반영 후', 'currency': ''}, **{f'krw_{k}': v for k, v in adjusted.items()}),
    ]


@app.route('/admin/note-aggregate/a2-securities-roll/manual-adj', methods=['POST'])
@require_permission('note.aggregate')
def admin_note_aggregate_a2_roll_manual_adj():
    """유가증권 증감내역 연결조정 줄 수기 입력 — {year, values: {beginning, acquisition, ...}}.
    빈값인 항목은 지운다 (기초는 전기 분개, 나머지는 0 으로 돌아감). 환율변동효과·기말은 입력받지 않는다."""
    body = request.get_json(silent=True) or {}
    year = (body.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    allowed = ['beginning'] + list(A2_ROLL_KEYS)
    vals = {}
    for k, raw in (body.get('values') or {}).items():
        if k not in allowed or raw in (None, ''):
            continue
        try:
            vals[k] = _parse_manual_amount(raw)
        except ValueError:
            return jsonify({'error': f'{k}: 금액을 숫자로 입력해주세요.'}), 400
    with FileLock(str(NOTE_AGG_MANUALS_FILE) + '.lock', timeout=10):
        data = _load_note_agg_manuals()
        sec = data.setdefault('a2_roll_adj', {})
        if vals:
            sec[year] = vals
        else:
            sec.pop(year, None)
        (data.get('a2_roll_opening_adj') or {}).pop(year, None)      # 예전 형식 정리
        _atomic_write_json(NOTE_AGG_MANUALS_FILE, data)
    print(f'[주석합산 A2-2] 연결조정 수기 {year} = {vals} ({session.get("username")})', flush=True)
    return jsonify({'ok': True, 'year': year, 'values': vals})


@app.route('/admin/note-aggregate/l3-pension-movement')
@require_permission('note.aggregate')
def admin_note_aggregate_l3_pension_movement():
    """L3 2. 퇴직연금운용자산의 변동.

    환율: 기초=전기말 spot / 변동(적립~기타증감)=avg / 기말=당기말 spot.
    환율변동효과 = 기말 - (기초 + Σ 변동분).
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    var_keys = ['contribution', 'payment', 'interest_income',
                'transfer', 'business_combination', 'others']
    agg = _l3_process_with_fx_effect(
        year, extract_l3_pension_funds_movement, var_keys, 'L3-2')
    _attach_l4_excel(agg, year, build_l3_pension_movement_excel,
                     'L3_퇴직연금자산변동', 'L3-2')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l3-pension-breakdown')
@require_permission('note.aggregate')
def admin_note_aggregate_l3_pension_breakdown():
    """L3 3. 퇴직연금운용자산의 구성내역 합산. 재무상태표(B/S) 성격이라 spot."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l3_pension_breakdown(path)
        dt = _time.time() - t0
        print(f'[주석합산 L3-3] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {}}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    asset_keys = ['cash', 'deposit', 'securities', 'bond', 'others']
    rows_out = []
    by_cur = {}
    totals_krw = {k: 0.0 for k in asset_keys}
    grand_total_krw = 0.0
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        if not any(d.get('amount') not in (None, 0) for d in items.values()):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        out = {'company': co['company'], 'currency': cur, 'spot': spot}
        co_total_krw = 0.0
        for k in asset_keys:
            local = (items.get(k) or {}).get('amount') or 0
            remarks = (items.get(k) or {}).get('remarks') or ''
            krw = local * spot if spot else 0
            out[f'local_{k}'] = local
            out[f'krw_{k}']   = krw
            out[f'remarks_{k}'] = remarks
            totals_krw[k] += krw
            co_total_krw += krw
            t = by_cur.setdefault(cur, {})
            t.setdefault(f'local_{k}', 0.0); t.setdefault(f'krw_{k}', 0.0)
            t[f'local_{k}'] += local
            t[f'krw_{k}']   += krw
        grand_total_krw += co_total_krw
        rows_out.append(out)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_by_item_krw': totals_krw,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_l3_pension_breakdown_excel,
                     'L3_퇴직연금구성', 'L3-3')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l3-pension-managers')
@require_permission('note.aggregate')
def admin_note_aggregate_l3_pension_managers():
    """L3 4. 퇴직연금운용자산의 운용사 합산. 재무상태표(B/S) 성격이라 spot."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l3_pension_managers(path)
        dt = _time.time() - t0
        print(f'[주석합산 L3-4] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'rows': result.get('rows') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    by_cur = {}
    grand_total_krw = 0.0
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        co_rows = co.get('rows') or []
        if not co_rows:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co_rows:
            local = row.get('amount') or 0
            krw = local * spot if spot else 0
            rows_out.append({
                'company':  co['company'],
                'name':     row.get('name') or '',
                'currency': cur,
                'spot':     spot,
                'local':    local,
                'krw':      krw,
                'remarks':  row.get('remarks') or '',
            })
            grand_total_krw += krw
            t = by_cur.setdefault(cur, {'local': 0.0, 'krw': 0.0})
            t['local'] += local
            t['krw']   += krw

    rows_out.sort(key=lambda r: (r['company'] or '', r['name'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_l3_pension_managers_excel,
                     'L3_퇴직연금운용사', 'L3-4')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l31-dbo')
@require_permission('note.aggregate')
def admin_note_aggregate_l31_dbo():
    """L3-1 1. 확정급여채무 변동 합산. P&L 성격 → avg."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    item_keys = ['beginning', 'current_service_cost', 'interest_cost',
                 'remeasurement', 'demographic_gain_loss', 'financial_gain_loss',
                 'experience_adjustment', 'payment',
                 'business_combination', 'others', 'ending']
    agg = _l3_process_pivot(year, extract_l31_dbo_changes,
                            item_keys, 'L3-1-1', rate_type='avg',
                            files=_l31_files(year))
    _attach_l4_excel(agg, year, build_l31_dbo_excel,
                     'L3-1_확정급여채무변동', 'L3-1-1')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l31-plan-asset')
@require_permission('note.aggregate')
def admin_note_aggregate_l31_plan_asset():
    """L3-1 2. 사외적립자산 공정가치 변동 합산. P&L 성격 → avg."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    item_keys = ['beginning', 'interest_income', 'return_excluding_interest',
                 'employer_contribution', 'payment',
                 'business_combination', 'others', 'ending']
    agg = _l3_process_pivot(year, extract_l31_plan_asset_changes,
                            item_keys, 'L3-1-2', rate_type='avg',
                            files=_l31_files(year))
    _attach_l4_excel(agg, year, build_l31_plan_asset_excel,
                     'L3-1_사외적립자산변동', 'L3-1-2')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l31-assumptions')
@require_permission('note.aggregate')
def admin_note_aggregate_l31_assumptions():
    """L3-1 3. 보험수리적 평가 가정치 — 합산 X, 최저/최고 입력 회사 표시.

    환율 환산 없음 (비율 자체이므로). 값은 raw 텍스트와 정규화된 비율을
    모두 반환. 다양한 형식 (0.0429, '4.29%', '2.27%~2.97%', '5.16% + 호봉률')은
    `_parse_rate_value()`로 정규화됨.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _l31_files(year)
    import time as _time

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        t0 = _time.time()
        result = extract_l31_assumptions(path)
        dt = _time.time() - t0
        print(f'[주석합산 L3-1-3] {company} - {dt:.1f}초', flush=True)
        return {'company': company,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {}}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        wg = items.get('wage_growth') or {}
        dr = items.get('discount_rate') or {}
        has_wg = wg.get('value') is not None
        has_dr = dr.get('value') is not None
        if not (has_wg or has_dr):
            continue
        with_data_count += 1
        rows_out.append({
            'company': co['company'],
            'wage_growth_raw':       wg.get('raw') or '',
            'wage_growth_value':     wg.get('value'),
            'wage_growth_value_min': wg.get('value_min'),
            'wage_growth_value_max': wg.get('value_max'),
            'discount_rate_raw':       dr.get('raw') or '',
            'discount_rate_value':     dr.get('value'),
            'discount_rate_value_min': dr.get('value_min'),
            'discount_rate_value_max': dr.get('value_max'),
        })

    rows_out.sort(key=lambda r: r['company'] or '')

    # 최저/최고 — 비교는 value_min(최저용) / value_max(최고용) 사용 (범위 입력 보정)
    extremes = {}
    for key in ('wage_growth', 'discount_rate'):
        min_key = f'{key}_value_min'
        max_key = f'{key}_value_max'
        min_candidates = [r for r in rows_out if r.get(min_key) is not None]
        max_candidates = [r for r in rows_out if r.get(max_key) is not None]
        min_row = min(min_candidates, key=lambda r: r[min_key]) \
                  if min_candidates else None
        max_row = max(max_candidates, key=lambda r: r[max_key]) \
                  if max_candidates else None
        extremes[key] = {
            'min': {
                'company': (min_row or {}).get('company'),
                'raw':     (min_row or {}).get(f'{key}_raw'),
                'value':   (min_row or {}).get(min_key),
            } if min_row else None,
            'max': {
                'company': (max_row or {}).get('company'),
                'raw':     (max_row or {}).get(f'{key}_raw'),
                'value':   (max_row or {}).get(max_key),
            } if max_row else None,
        }

    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'extremes': extremes,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3-1 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_l31_assumptions_excel,
                     'L3-1_보험수리가정치', 'L3-1-3')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l31-sensitivity')
@require_permission('note.aggregate')
def admin_note_aggregate_l31_sensitivity():
    """L3-1 4. 보험수리적 가정의 변동 영향 합산. B/S 시점 영향 → spot."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _l31_files(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l31_sensitivity(path)
        dt = _time.time() - t0
        print(f'[주석합산 L3-1-4] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {}}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    # 4개 키: wage_growth_up/down, discount_rate_up/down
    sub_keys = ['wage_growth_up', 'wage_growth_down',
                'discount_rate_up', 'discount_rate_down']
    rows_out = []
    by_cur = {}
    totals_krw = {k: 0.0 for k in sub_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        # 데이터 있는지: 어느 하나라도 not None and not 0
        has_any = any(
            ((items.get(g) or {}).get(d) not in (None, 0))
            for g in ('wage_growth', 'discount_rate')
            for d in ('up', 'down')
        )
        if not has_any:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        out = {'company': co['company'], 'currency': cur, 'spot': spot}
        for g in ('wage_growth', 'discount_rate'):
            for d in ('up', 'down'):
                local = (items.get(g) or {}).get(d) or 0
                krw = local * spot if spot else 0
                out[f'local_{g}_{d}'] = local
                out[f'krw_{g}_{d}']   = krw
                totals_krw[f'{g}_{d}'] += krw
                t = by_cur.setdefault(cur, {})
                t.setdefault(f'local_{g}_{d}', 0.0)
                t.setdefault(f'krw_{g}_{d}', 0.0)
                t[f'local_{g}_{d}'] += local
                t[f'krw_{g}_{d}']   += krw
        rows_out.append(out)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_by_item_krw': totals_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3-1 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_l31_sensitivity_excel,
                     'L3-1_민감도', 'L3-1-4')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l31-plan-breakdown')
@require_permission('note.aggregate')
def admin_note_aggregate_l31_plan_breakdown():
    """L3-1 5. 사외적립자산 구성내역 합산. B/S → spot."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _l31_files(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l31_plan_breakdown(path)
        dt = _time.time() - t0
        print(f'[주석합산 L3-1-5] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {}}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    asset_keys = ['cash', 'deposit', 'securities', 'bond', 'others']
    rows_out = []
    by_cur = {}
    totals_krw = {k: 0.0 for k in asset_keys}
    grand_total_krw = 0.0
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        if not any(d.get('amount') not in (None, 0) for d in items.values()):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        out = {'company': co['company'], 'currency': cur, 'spot': spot}
        co_total = 0.0
        for k in asset_keys:
            local = (items.get(k) or {}).get('amount') or 0
            remarks = (items.get(k) or {}).get('remarks') or ''
            krw = local * spot if spot else 0
            out[f'local_{k}'] = local
            out[f'krw_{k}']   = krw
            out[f'remarks_{k}'] = remarks
            totals_krw[k] += krw
            co_total += krw
            t = by_cur.setdefault(cur, {})
            t.setdefault(f'local_{k}', 0.0); t.setdefault(f'krw_{k}', 0.0)
            t[f'local_{k}'] += local
            t[f'krw_{k}']   += krw
        grand_total_krw += co_total
        rows_out.append(out)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_by_item_krw': totals_krw,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3-1 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_l31_plan_breakdown_excel,
                     'L3-1_사외적립구성', 'L3-1-5')
    return jsonify(agg)


@app.route('/admin/note-aggregate/l31-plan-managers')
@require_permission('note.aggregate')
def admin_note_aggregate_l31_plan_managers():
    """L3-1 6. 사외적립자산 운용사 합산 (L3 4번과 동일 패턴). B/S → spot."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _l31_files(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_l31_plan_managers(path)
        dt = _time.time() - t0
        print(f'[주석합산 L3-1-6] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'rows': result.get('rows') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    by_cur = {}
    grand_total_krw = 0.0
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        co_rows = co.get('rows') or []
        if not co_rows:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        for row in co_rows:
            local = row.get('amount') or 0
            krw = local * spot if spot else 0
            rows_out.append({
                'company':  co['company'],
                'name':     row.get('name') or '',
                'currency': cur,
                'spot':     spot,
                'local':    local,
                'krw':      krw,
                'remarks':  row.get('remarks') or '',
            })
            grand_total_krw += krw
            t = by_cur.setdefault(cur, {'local': 0.0, 'krw': 0.0})
            t['local'] += local; t['krw'] += krw

    rows_out.sort(key=lambda r: (r['company'] or '', r['name'] or ''))
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'grand_total_krw': grand_total_krw,
        'total_by_currency': by_cur,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'L3-1 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_l31_plan_managers_excel,
                     'L3-1_사외적립운용사', 'L3-1-6')
    return jsonify(agg)


# ──────────────────────────────────────────────────────────────────────
# TX 시트 — 법인세 합산 라우트 (1 / 3 / 3-1 / 4 / 5 / 5-1)
# ──────────────────────────────────────────────────────────────────────

def _tx1_adj(year, company_rows):
    """TX 1 감가상각비 줄에 넣을 이연법인세 연결조정 — tx_deferred_adjust 의 adj 모양. 반환: (adj, 오류 문구 또는 None)"""
    try:
        g = next((g for g in consol_list_groups() if (g.get('name') or '').strip() == MGMT_GROUP_NAME), None)
        if not g:
            raise RuntimeError(f"'{MGMT_GROUP_NAME}' 연결그룹을 찾을 수 없습니다.")
        ctx = _compute_group_internal(g['id'], year)
        if not (ctx.get('files') or []):
            raise RuntimeError(f'{year} 연결 자료가 없습니다.')

        def gaps(t, col):                              # 회사별 재무상태표 − TX 시트
            diff = {}
            for co, v in t['pkg'].items():
                diff.setdefault(_norm_company_name(co), [co, 0.0])[1] += v[2]
            for r in company_rows:
                diff.setdefault(_norm_company_name(r['company']), [r['company'], 0.0])[1] -= r[col]
            return sorted(((n, x) for n, x in diff.values() if abs(x) > 1e6), key=lambda x: -abs(x[1]))

        t = _tax18_adj(ctx)
        dt, left, fixed = tx_dt_corrections(t, gaps(t, 'krw_ending'))
        prior, beg = _prior_q4_period(year), None
        if prior and _valid_year(prior):
            pctx = _compute_group_internal(g['id'], prior)
            if pctx.get('files'):
                pt = _tax18_adj(pctx)
                beg = tx_dt_corrections(pt, gaps(pt, 'krw_beginning'))[0]
        bs = sum((1 if code[0] == '1' else -1) * float(r.get('final') or 0) for r in ctx['result']['rows']
                 for code in [str(r.get('code') or '').strip()]
                 if r.get('kind') == 'detail' and code[:1] in ('1', '2') and '이연법인세' in str(r.get('name') or ''))
        return {'ending': dt, 'beginning': beg, 'prior': prior, 'bs': bs, 'gaps': left, 'fixed': fixed}, None
    except Exception as e:  # noqa: BLE001
        print(f'[주석합산 TX-1] 이연법인세 연결조정 실패: {e}', flush=True)
        return None, str(e)


@app.route('/admin/note-aggregate/tx-deferred-tax-changes')
@require_permission('note.aggregate')
def admin_note_aggregate_tx_deferred_tax_changes():
    """TX 1. 이연법인세자산(부채) 증감내용 합산.

    각 행 = (kor_label, current_flag).
    환율: 기초 = 전기말(전년 4분기) spot / 기말 = 당기말 spot,
          증감(KRW) = 기말 KRW − 기초 KRW (환율변동효과 포함).
    카테고리 = (kor_label, current_flag) 키로 그룹화하여
    회사 수 + 기초/기말/증감 KRW 합계 표시. 감가상각비 줄에는 이연법인세 연결조정을 더한다.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)
    central_prior   = _get_prior_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        if currency == 'KRW':
            spot = 1.0; prior_spot = 1.0
        else:
            cc = central_current.get(currency) or {}
            cp = central_prior.get(currency) or {}
            spot       = cc.get('spot') or ex.get('fx_spot_current') or None
            prior_spot = cp.get('spot') or ex.get('fx_spot_prior') or 0
        t0 = _time.time()
        result = extract_tx_deferred_tax_changes(path)
        dt = _time.time() - t0
        print(f'[주석합산 TX-1] {company} - {dt:.1f}초 '
              f'(prior={prior_spot}, spot={spot})', flush=True)
        return {'company': company, 'currency': currency,
                'spot': spot, 'prior_spot': prior_spot,
                'statutory_rate': result.get('statutory_rate'),
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'rows': result.get('rows') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    # ─── 기초 일시적차이 = 전년도 4분기 주석의 '기말 일시적차이' ───────────
    #   전년 Q4 패키지 파일이 있으면: (그 파일 기말 잔액 × 전기말 spot) ÷ 그 파일 법정세율
    #   해당 분기 파일이 없으면(첫해 등) 비워둠 — 세팅만 되어 있고 값은 None.
    prior_year = _prior_q4_period(year)
    prior_temp_diff = {}  # (norm_company, kor_label, current_flag) → 기말 일시적차이(KRW)
    if prior_year:
        cur_norms = {_norm_company_name(f.get('company')) for f in valid}

        def _process_prior(f):
            path = f.get('path'); company = f.get('company')
            if not path or not company:
                return None
            norm = _norm_company_name(company)
            if norm not in cur_norms:
                return None
            pex = f.get('extracted') or {}
            pcur = (pex.get('currency') or 'KRW').strip().upper() or 'KRW'
            if pcur == 'KRW':
                pspot = 1.0
            else:
                pspot = (central_prior.get(pcur) or {}).get('spot') \
                        or pex.get('fx_spot_current') or 0
            pres = extract_tx_deferred_tax_changes(path)
            return {'norm': norm, 'spot': pspot,
                    'rate': pres.get('statutory_rate'),
                    'rows': pres.get('rows') or [],
                    'sheet_found': pres.get('sheet_found'),
                    'error': pres.get('error')}

        prior_files = _collect_files_for_year(prior_year)
        pvalid = [f for f in prior_files if f.get('path') and f.get('company')]
        if pvalid:
            pworkers = min(8, max(1, len(pvalid)))
            with ThreadPoolExecutor(max_workers=pworkers) as exr:
                prior_results = [r for r in exr.map(_process_prior, pvalid) if r]
            for pr in prior_results:
                if pr.get('error') or not pr.get('sheet_found'):
                    continue
                prate = pr.get('rate')
                pspot = pr.get('spot') or 0
                if not prate:
                    continue
                for it in pr['rows']:
                    end_krw = (it.get('ending') or 0) * pspot
                    key = (pr['norm'], it.get('kor_label'),
                           it.get('current_flag') or '')
                    prior_temp_diff[key] = end_krw / prate

    company_rows = []
    cat_map = {}  # (kor, cur_flag) → {company_count, beg, end, chg}
    totals_krw = {'beginning': 0.0, 'ending': 0.0, 'change': 0.0}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('rows') or []
        if not items:
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        prior_spot = co.get('prior_spot') or (1.0 if cur == 'KRW' else 0)
        rate = co.get('statutory_rate') or None  # 분율(0.22) / 0·None은 미적용
        co_norm = _norm_company_name(co['company'])
        for it in items:
            beg = it.get('beginning') or 0
            end = it.get('ending') or 0
            chg = it.get('change') or 0
            beg_krw = beg * prior_spot if prior_spot else 0
            end_krw = end * spot if spot else 0
            chg_krw = end_krw - beg_krw
            # 기말 일시적차이 = 기말 환산액 ÷ 법정세율
            end_temp = (end_krw / rate) if rate else None
            # 기초 일시적차이 = 전년도 4분기 주석의 기말 일시적차이 (없으면 None)
            beg_temp = prior_temp_diff.get(
                (co_norm, it['kor_label'], it.get('current_flag') or ''))
            company_rows.append({
                'company': co['company'], 'currency': cur,
                'spot': spot, 'prior_spot': prior_spot,
                'statutory_rate': rate,
                'kor_label': it['kor_label'],
                'current_flag': it.get('current_flag') or '',
                'local_beginning': beg, 'local_ending': end, 'local_change': chg,
                'krw_beginning':   beg_krw,
                'krw_ending':      end_krw,
                'krw_change':      chg_krw,
                'beginning_temp_diff': beg_temp,
                'ending_temp_diff':    end_temp,
            })
            totals_krw['beginning'] += beg_krw
            totals_krw['ending']    += end_krw
            totals_krw['change']    += chg_krw
            ck = (it['kor_label'], it.get('current_flag') or '')
            entry = cat_map.setdefault(ck, {
                'kor_label': ck[0], 'current_flag': ck[1],
                'company_count': 0,
                'beginning_krw': 0.0, 'ending_krw': 0.0, 'change_krw': 0.0,
                '_seen_companies': set(),
            })
            if co['company'] not in entry['_seen_companies']:
                entry['_seen_companies'].add(co['company'])
                entry['company_count'] += 1
            entry['beginning_krw'] += beg_krw
            entry['ending_krw']    += end_krw
            entry['change_krw']    += chg_krw

    categories = []
    for cat in cat_map.values():
        cat.pop('_seen_companies', None)
        categories.append(cat)
    # 감가상각비 줄과 전체 합계에 이연법인세 연결조정 반영 (회사별 상세는 패키지 값)
    adjust_notes = (tx_deferred_adjust(categories, totals_krw, *_tx1_adj(year, company_rows))
                    if company_rows else [])
    totals_temp, temp_notes = tx_temp_diff_totals(categories, company_rows)
    categories.sort(key=lambda c: (c['kor_label'], c['current_flag']))
    company_rows.sort(key=lambda r: (r['company'] or '', r['kor_label'] or ''))

    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'categories': categories,
        'totals_krw': totals_krw,
        'totals_temp_diff': totals_temp,
        'adjust_notes': adjust_notes + temp_notes,
        'company_rows': company_rows,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'TX 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_tx_deferred_tax_changes_excel,
                     'TX_이연법인세_변동', 'TX-1')
    return jsonify(agg)


@app.route('/admin/note-aggregate/tx-income-tax-breakdown')
@require_permission('note.aggregate')
def admin_note_aggregate_tx_income_tax_breakdown():
    """TX 3. 법인세비용의 구성내역 합산. P&L → avg."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    item_keys = ['current_tax', 'deferred_temp_diff', 'deferred_equity',
                 'additional_refund', 'total_expense']
    agg = _l3_process_pivot(year, extract_tx_income_tax_breakdown,
                            item_keys, 'TX-3', rate_type='avg',
                            with_groups=True)
    _attach_l4_excel(agg, year, build_tx_income_tax_breakdown_excel,
                     'TX_법인세구성', 'TX-3')
    return jsonify(agg)


@app.route('/admin/note-aggregate/tx-equity-deferred-tax')
@require_permission('note.aggregate')
def admin_note_aggregate_tx_equity_deferred_tax():
    """TX 3-1. 자본 직접 부과 이연법인세 변동액 명세 합산. avg 환율."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    item_keys = ['revaluation', 'actuarial', 'afs_securities', 'fvoci',
                 'equity_method', 'fx_translation', 'derivatives',
                 'others', 'total']

    # extractor가 items dict에 __total을 'total'로 매핑하도록 어댑터
    def _adapter(path):
        r = extract_tx_equity_deferred_tax(path)
        if r.get('items'):
            r['items']['total'] = r['items'].pop('__total', None)
        return r

    agg = _l3_process_pivot(year, _adapter, item_keys, 'TX-3-1', rate_type='avg')
    _attach_l4_excel(agg, year, build_tx_equity_deferred_tax_excel,
                     'TX_자본직접부과', 'TX-3-1')
    return jsonify(agg)


TX4_PL_LINES = {'pretax_income': 'Ⅷ.법인세비용차감전순이익', 'total_expense': 'Ⅸ.법인세비용'}


def _tx4_fs(year):
    """TX 4 합계를 맞출 글로벌세아 연결 손익계산서 세전이익·법인세비용 (원). 반환: ({키: 금액}, 오류 문구 또는 None)"""
    try:
        rows, fs = _mgmt_report_rows(year, 'PL'), {}
        for key, name in TX4_PL_LINES.items():
            r = next((r for r in rows if (r.get('name') or '').replace(' ', '') == name), None)
            if r is None:
                raise RuntimeError(f"손익계산서에서 '{name}' 줄을 찾을 수 없습니다.")
            fs[key] = float(r.get('cur') or 0)
        return fs, None
    except Exception as e:  # noqa: BLE001
        print(f'[주석합산 TX-4] 손익계산서 금액 실패: {e}', flush=True)
        return {}, str(e)


@app.route('/admin/note-aggregate/tx-reconciliation')
@require_permission('note.aggregate')
def admin_note_aggregate_tx_reconciliation():
    """TX 4. Reconciliation 합산. P&L → avg. 유효세율은 회사별 표시."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    item_keys = ['pretax_income', 'tax_at_statutory', 'permanent_diff',
                 'tax_credit', 'additional_refund', 'unrecognized_change',
                 'total_expense']

    # 유효세율을 별도로 보존
    rate_by_company = {}

    def _adapter(path):
        r = extract_tx_reconciliation(path)
        # rate_by_company는 후처리에서 채움
        r['_effective_rate'] = r.get('effective_rate')
        return r

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        rate = (central_current.get(currency) or {}).get('avg') \
               or ex.get('fx_avg') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_tx_reconciliation(path)
        dt = _time.time() - t0
        print(f'[주석합산 TX-4] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': rate,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'items': result.get('items') or {},
                'effective_rate': result.get('effective_rate')}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    rows_out = []
    totals_krw = {k: 0.0 for k in item_keys}
    with_data_count = 0
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        items = co.get('items') or {}
        # 유효세율이라도 있으면 표시
        has_any = any(v not in (None, 0) for v in items.values())
        if not has_any and co.get('effective_rate') in (None, 0):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        rate = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        out = {'company': co['company'], 'currency': cur, 'spot': rate,
               'effective_rate': co.get('effective_rate')}
        for k in item_keys:
            local = items.get(k) or 0
            krw = local * rate if rate else 0
            out[f'local_{k}'] = local
            out[f'krw_{k}']   = krw
            totals_krw[k] += krw
        rows_out.append(out)

    rows_out.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'rows': rows_out,
        'totals_by_item_krw': totals_krw,
        'group_subtotals': _build_group_subtotals(year, rows_out, item_keys),
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'TX 시트 없음'} for r in errors],
    }
    if rows_out:                       # 합계 아래 조정·조정후 줄 (손익계산서에 맞춤)
        r = tx_reconciliation_adjust(totals_krw, *_tx4_fs(year))
        agg.update(adjust=r['adjust'], adjusted=r['adjusted'], adjust_notes=r['notes'])
    _attach_l4_excel(agg, year, build_tx_reconciliation_excel,
                     'TX_Reconciliation', 'TX-4')
    return jsonify(agg)


@app.route('/admin/note-aggregate/tx-unrecognized')
@require_permission('note.aggregate')
def admin_note_aggregate_tx_unrecognized():
    """TX 5. 미인식 일시적차이 합산. 잔액 → spot."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    item_keys = ['loss_carryforward', 'others']
    agg = _l3_process_pivot(year, extract_tx_unrecognized_temp_diff,
                            item_keys, 'TX-5', rate_type='spot')
    _attach_l4_excel(agg, year, build_tx_unrecognized_excel,
                     'TX_미인식일시적차이', 'TX-5')
    return jsonify(agg)


@app.route('/admin/note-aggregate/tx-loss-maturity')
@require_permission('note.aggregate')
def admin_note_aggregate_tx_loss_maturity():
    """TX 5-1. 이월결손금 만기 합산. 잔액 → spot.

    만기 라벨이 회계연도별로 다름 → 라벨 그대로 사용해서 동일 라벨 회사들만
    같은 bucket으로 합산.
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    files = _collect_files_for_year(year)
    import time as _time
    central_current = _get_current_fx_for_period(year)

    def _process(f):
        path = f.get('path'); company = f.get('company')
        if not path or not company:
            return None
        ex = f.get('extracted') or {}
        currency = (ex.get('currency') or 'KRW').strip().upper() or 'KRW'
        spot = (central_current.get(currency) or {}).get('spot') \
               or ex.get('fx_spot_current') or (1.0 if currency == 'KRW' else None)
        t0 = _time.time()
        result = extract_tx_loss_carryforward_maturity(path)
        dt = _time.time() - t0
        print(f'[주석합산 TX-5-1] {company} - {dt:.1f}초', flush=True)
        return {'company': company, 'currency': currency, 'spot': spot,
                'sheet_found': result.get('sheet_found'),
                'error': result.get('error'),
                'buckets': result.get('buckets') or []}

    valid = [f for f in files if f.get('path') and f.get('company')]
    workers = min(8, max(1, len(valid))) if valid else 1
    with ThreadPoolExecutor(max_workers=workers) as exr:
        per_company = [r for r in exr.map(_process, valid) if r is not None]

    bucket_map = {}  # label → {'total_krw','company_count','_companies'}
    company_rows = []
    grand_total_krw = 0.0
    with_data_count = 0
    label_order = []  # 첫 등장 순서 유지
    for co in per_company:
        if co.get('error') or not co.get('sheet_found'):
            continue
        buckets = co.get('buckets') or []
        if not any((b.get('amount') or 0) != 0 for b in buckets):
            continue
        with_data_count += 1
        cur = co.get('currency') or 'KRW'
        spot = co.get('spot') or (1.0 if cur == 'KRW' else 0)
        co_buckets = []
        for b in buckets:
            lbl = b.get('label')
            amount = b.get('amount') or 0
            krw = amount * spot if spot else 0
            co_buckets.append({'label': lbl, 'local': amount, 'krw': krw})
            entry = bucket_map.get(lbl)
            if entry is None:
                entry = bucket_map[lbl] = {
                    'label': lbl, 'total_krw': 0.0,
                    'company_count': 0, '_companies': set(),
                }
                label_order.append(lbl)
            if amount != 0:
                if co['company'] not in entry['_companies']:
                    entry['_companies'].add(co['company'])
                    entry['company_count'] += 1
                entry['total_krw'] += krw
                grand_total_krw += krw
        company_rows.append({
            'company': co['company'], 'currency': cur, 'spot': spot,
            'buckets': co_buckets,
        })

    # label_order 순서 유지 (After XXXX 는 항상 마지막으로 정렬)
    def _ord_key(lbl):
        s = str(lbl)
        if s.lower().startswith('after'):
            return (1, s)
        return (0, s)
    label_order_sorted = sorted(label_order, key=_ord_key)
    buckets_list = []
    for lbl in label_order_sorted:
        e = bucket_map[lbl]
        e.pop('_companies', None)
        buckets_list.append(e)

    company_rows.sort(key=lambda r: r['company'] or '')
    errors = [r for r in per_company if r.get('error') or not r.get('sheet_found')]
    agg = {
        'year': year, 'scanned': len(per_company),
        'with_data_count': with_data_count,
        'buckets': buckets_list,
        'grand_total_krw': grand_total_krw,
        'company_rows': company_rows,
        'errors': [{'company': r['company'],
                    'reason': r.get('error') or 'TX 시트 없음'} for r in errors],
    }
    _attach_l4_excel(agg, year, build_tx_loss_maturity_excel,
                     'TX_이월결손금만기', 'TX-5-1')
    return jsonify(agg)


# 통합 다운로드 — 시트별 sub-route 목록
_NOTE_AGGREGATE_SECTIONS = [
    ('l1',                       'l1-borrowings'),
    ('l2_long_term_borrowings',  'l2-long-term-borrowings'),
    ('l2_debentures',            'l2-debentures'),
    ('l2_maturity',              'l2-maturity-analysis'),
    ('l3_severance',             'l3-severance'),
    ('l3_pension_movement',      'l3-pension-movement'),
    ('l3_pension_breakdown',     'l3-pension-breakdown'),
    ('l3_pension_managers',      'l3-pension-managers'),
    ('l31_dbo',                  'l31-dbo'),
    ('l31_plan_asset',           'l31-plan-asset'),
    ('l31_assumptions',          'l31-assumptions'),
    ('l31_sensitivity',          'l31-sensitivity'),
    ('l31_plan_breakdown',       'l31-plan-breakdown'),
    ('l31_plan_managers',        'l31-plan-managers'),
    ('tx_deferred_tax_changes',  'tx-deferred-tax-changes'),
    ('tx_income_tax_breakdown',  'tx-income-tax-breakdown'),
    ('tx_equity_deferred_tax',   'tx-equity-deferred-tax'),
    ('tx_reconciliation',        'tx-reconciliation'),
    ('tx_unrecognized',          'tx-unrecognized'),
    ('tx_loss_maturity',         'tx-loss-maturity'),
    ('l4_loan_facility',         'l4-loan-facility'),
    ('l4_lc',                    'l4-lc'),
    ('l4_export',                'l4-export'),
    ('l4_guarantees_received',   'l4-guarantees-received'),
    ('l4_guarantees_provided',   'l4-guarantees-provided'),
    ('l4_lawsuits',              'l4-lawsuits'),
    ('l4_restricted_financial',  'l4-restricted-financial'),
    ('l4_insured_ppe',           'l4-insured-ppe'),
    ('l4_pledged_proceeds',      'l4-pledged-proceeds'),
    ('l4_pledged_assets',        'l4-pledged-assets'),
    ('l4_subsequent_events',     'l4-subsequent-events'),
    ('l4_other_commitments',     'l4-other-commitments'),
    ('l5_noncash',               'l5-noncash'),
    ('l5_ppe_payables',          'l5-ppe-payables'),
    ('l6_provisions',            'l6-provisions'),
    ('a2_securities',            'a2-securities'),
    ('a2_securities_roll',       'a2-securities-roll'),
    ('a3_investment_pl',         'a3-investment-pl'),
    ('a3_land_investment',       'a3-land-investment'),
    ('a3_land_ppe',              'a3-land-ppe'),
    ('a3_ip_roll',               'a3-ip-roll'),
    ('a4_construction_balance',  'a4-construction-balance'),
    ('a4_construction_profit',   'a4-construction-profit'),
    ('a4_contract_balance',      'a4-contract-balance'),
    ('a5_rou_changes',           'a5-rou-changes'),
    ('a5_lease_pl',              'a5-lease-pl'),
    ('a6_derivatives',           'a6-derivatives'),
    ('a7_equity_method',         'a7-equity-method'),
    ('f1_ppe',                   'f1-ppe'),
    ('f2_intangible',            'f2-intangible'),
    ('f2_goodwill',              'f2-goodwill'),
]


@app.route('/admin/note-aggregate/all-in-one')
@require_permission('note.aggregate')
def admin_note_aggregate_all_in_one():
    """모든 주석합산 결과를 단일 워크북에 시트별로 작성한 엑셀 다운로드 URL 반환."""
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    import time as _time
    t0 = _time.time()
    all_aggs = _note_aggregate_collect(year)

    # 통합 엑셀 생성 — 파일명에 timestamp 포함하여 브라우저 캐시 회피
    download_url = None
    excel_filename = None
    sheet_count = 0
    try:
        out_dir = RESULTS_DIR / 'note_aggregate'
        out_dir.mkdir(parents=True, exist_ok=True)
        timestamp = _time.strftime('%Y%m%d_%H%M%S')
        excel_filename = f'주석합산_전체_{year}_{timestamp}.xlsx'
        out_path = out_dir / excel_filename
        build_all_in_one_excel(year, all_aggs, out_path)
        # 실제 생성된 시트 개수 확인
        try:
            from openpyxl import load_workbook
            _wb = load_workbook(str(out_path), read_only=True)
            sheet_count = len(_wb.sheetnames)
            print(f'[주석합산 ALL] 생성된 시트 ({sheet_count}개): {_wb.sheetnames}',
                  flush=True)
            _wb.close()
        except Exception:
            pass
        download_url = url_for('download_note_aggregate', filename=excel_filename)
        print(f'[주석합산 ALL] 엑셀 생성 완료: {_time.time()-t0:.1f}초', flush=True)
    except Exception as e:
        import traceback
        traceback.print_exc()
        print(f'[주석합산 ALL] 엑셀 생성 실패: {e}', flush=True)
        return jsonify({'error': f'엑셀 생성 실패: {e}'}), 500

    return jsonify({
        'year': year,
        'sections_count': len(all_aggs),
        'sheets_count': sheet_count,
        'download_url': download_url,
        'excel_filename': excel_filename,
        'elapsed_seconds': round(_time.time() - t0, 1),
    })


def _note_aggregate_collect(year):
    """주석합산 각 항목(sub-route)을 실행해 {key: agg} 로 모은다.
    sub-route 를 test_client 로 호출하므로 현재 사용자의 권한이 그대로 적용된다."""
    import time as _time
    t0 = _time.time()
    print(f'[주석합산 ALL] 시작: {year}, 섹션 {len(_NOTE_AGGREGATE_SECTIONS)}개,'
          f' 현재 사용자={session.get("username")!r}', flush=True)

    # test_client로 자기 자신 호출 — 현재 세션을 복사해 인증 유지
    client = app.test_client()
    # 현재 세션 데이터를 sub-route에 그대로 전달
    current_session = dict(session)
    with client.session_transaction() as sub_sess:
        for k, v in current_session.items():
            sub_sess[k] = v

    all_aggs = {}
    for key, route in _NOTE_AGGREGATE_SECTIONS:
        url = f'/admin/note-aggregate/{route}?year={year}'
        ts = _time.time()
        resp = client.get(url)
        dt = _time.time() - ts
        if resp.status_code == 200:
            try:
                agg = resp.get_json() or {}
                all_aggs[key] = agg
                # 진단 로그: rows / categories 수
                if 'categories' in agg:
                    n = sum(len(c.get('rows') or []) for c in agg.get('categories') or [])
                else:
                    n = len(agg.get('rows') or [])
                print(f'[주석합산 ALL]   {key:30s} status=200 rows={n:4d} '
                      f'scanned={agg.get("scanned",0)} {dt:5.1f}초', flush=True)
            except Exception as e:
                print(f'[주석합산 ALL] {key} JSON 파싱 실패: {e}', flush=True)
                all_aggs[key] = {}
        else:
            body = resp.get_data(as_text=True)[:200]
            print(f'[주석합산 ALL] {key} 실패 status={resp.status_code} '
                  f'body={body!r}', flush=True)
            all_aggs[key] = {}

    print(f'[주석합산 ALL] 모든 sub-route 완료: {_time.time()-t0:.1f}초', flush=True)
    # 어떤 섹션이 데이터 있고 어떤 게 비어있는지 진단
    nonempty_keys = sorted([k for k, v in all_aggs.items()
                            if isinstance(v, dict) and (
                                v.get('rows') or v.get('categories'))])
    print(f'[주석합산 ALL] 데이터 있는 섹션 ({len(nonempty_keys)}/{len(all_aggs)}):'
          f' {nonempty_keys}', flush=True)
    return all_aggs


@app.route('/admin/note-aggregate/download/<path:filename>')
@require_permission('note.aggregate')
def download_note_aggregate(filename):
    """주석 합산 결과 엑셀 다운로드."""
    # 경로 탈출 방지: filename은 단순 파일명만 허용
    if '/' in filename or '\\' in filename or '..' in filename:
        return '잘못된 파일명입니다.', 400
    path = RESULTS_DIR / 'note_aggregate' / filename
    if not path.exists():
        return '파일을 찾을 수 없습니다.', 404
    return send_file(str(path.resolve()), as_attachment=True, download_name=filename)


# ─── 환율 관리 라우트 ─────────────────────────────────────────────────────────

@app.route('/admin/fx-rates/periods', methods=['GET'])
@login_required
def admin_fx_rates_periods():
    """환율 모달 분기 드롭다운용 목록.
    결산기간(years)과 비교용 보조분기(fx_only_years)를 구분해 반환.
    보조분기는 결산 흐름에 노출되지 않고 환율 입력만 가능.
    """
    return jsonify({
        'years':         list(YEARS_DATA.get('years', [])),
        'fx_only_years': list(YEARS_DATA.get('fx_only_years', [])),
        'default':       YEARS_DATA.get('default'),
    })


@app.route('/admin/fx-rates/<year>/data', methods=['GET'])
@login_required
def admin_fx_rates_data(year):
    """환율 데이터 조회 API (메인 페이지 모달에서 사용)."""
    if not _valid_fx_year(year):
        return jsonify({'error': '유효하지 않은 기간'}), 400

    current_rates = _get_current_fx_for_period(year)
    is_first_year = (year == WCE_FIRST_YEAR)
    prior_year_label = _prior_q4_period(year)
    prior_rates = _get_prior_fx_for_period(year)
    pkg_currencies = _get_currencies_from_packages(year)
    all_currencies = sorted(
        (set(current_rates.keys()) | set(pkg_currencies) | set(prior_rates.keys())
         | _known_currencies_before(year)) - {'KRW'}
    )

    return jsonify({
        'year': year,
        'current_rates': current_rates,
        'prior_rates': prior_rates,
        'prior_auto': not is_first_year,
        'prior_year_label': prior_year_label,
        'is_first_year': is_first_year,
        'all_currencies': all_currencies,
    })


@app.route('/admin/fx-rates/<year>', methods=['POST'])
@require_permission('fx.manage')
def admin_fx_rates_save(year):
    """환율 저장 API."""
    if not _valid_fx_year(year):
        return jsonify({'error': '유효하지 않은 기간'}), 400
    if _is_locked(year):
        return jsonify({'error': f'{year} 결산기간은 마감되어 환율을 저장할 수 없습니다. '
                                 f'(수정하려면 결산기간 관리에서 마감 해제)'}), 403

    payload = request.get_json(silent=True) or {}

    def _to_float(v):
        if v in (None, ''):
            return None
        try:
            return float(str(v).replace(',', '').strip())
        except Exception:
            return None

    fx_all = _load_fx_rates()
    if year not in fx_all:
        fx_all[year] = {}

    # 당기 환율 저장
    new_current = {}
    for cur_key, rates in (payload.get('current') or {}).items():
        key = str(cur_key).strip().upper()
        if not key or key == 'KRW':
            continue
        spot = _to_float(rates.get('spot'))
        avg  = _to_float(rates.get('avg'))
        if spot is not None or avg is not None:
            new_current[key] = {'spot': spot, 'avg': avg}
    fx_all[year]['current'] = new_current

    # 전기 환율 (WCE_FIRST_YEAR만 수동 저장 허용)
    if year == WCE_FIRST_YEAR:
        new_prior = {}
        for cur_key, rates in (payload.get('prior') or {}).items():
            key = str(cur_key).strip().upper()
            if not key or key == 'KRW':
                continue
            spot = _to_float(rates.get('spot'))
            avg  = _to_float(rates.get('avg'))
            if spot is not None or avg is not None:
                new_prior[key] = {'spot': spot, 'avg': avg}
        fx_all[year]['prior'] = new_prior

    _save_fx_rates(fx_all)
    return jsonify({'ok': True, 'year': year, 'currencies_saved': len(new_current)})


@app.route('/admin/fx-rates/<year>/reapply', methods=['POST'])
@require_permission('fx.manage')
def admin_fx_rates_reapply(year):
    """이 기간 업로드된 패키지를 중앙 환율로 재환산.

    payload (선택): {'ids': ['<file_id>', ...]}
      - 지정 시: 해당 ID의 파일만 처리
      - 미지정/빈 배열: 이 기간 전체 파일 처리

    - currency==KRW 파일은 스킵
    - 중앙 환율이 전혀 없는 통화도 스킵 (변경할 게 없음)
    """
    if not _valid_fx_year(year):
        return jsonify({'error': '유효하지 않은 기간'}), 400
    if _is_locked(year):
        return jsonify({'error': f'{year} 결산기간은 마감되어 재환산할 수 없습니다. '
                                 f'(수정하려면 결산기간 관리에서 마감 해제)'}), 403

    payload = request.get_json(silent=True) or {}
    selected_ids = payload.get('ids') or []
    id_set = set(selected_ids) if selected_ids else None

    targets = [
        e for e in uploaded_files
        if e.get('year') == year
        and (id_set is None or e.get('id') in id_set)
    ]
    ok_list, skipped_list, failed_list = [], [], []

    for entry in targets:
        cur = (entry.get('extracted') or {}).get('currency')
        if not cur or cur.upper() == 'KRW':
            skipped_list.append({'name': entry.get('original_name'), 'reason': 'KRW'})
            continue
        rates = _get_central_rates_for(year, cur)
        if not rates:
            skipped_list.append({'name': entry.get('original_name'), 'reason': '중앙 환율 미입력'})
            continue
        try:
            data = extract(entry['path'], central_rates=rates)
            entry['extracted'] = data
            entry['company'] = data['company']
            entry['sheet_summary'] = {
                s: len(rows) for s, rows in data['sheets'].items() if rows
            }
            ok_list.append({
                'name': entry.get('original_name'),
                'currency': cur,
                'avg': data.get('fx_avg'),
                'spot_current': data.get('fx_spot_current'),
            })
        except Exception as e:
            print(f'[재환산 실패] {entry.get("original_name")}: {e}',
                  file=sys.stderr, flush=True)
            failed_list.append({'name': entry.get('original_name'), 'error': str(e)})

    _save_state()
    return jsonify({
        'ok': True,
        'updated': len(ok_list),
        'skipped': len(skipped_list),
        'failed': len(failed_list),
        'details': {'ok': ok_list, 'skipped': skipped_list, 'failed': failed_list},
    })


@app.route('/admin/fx-rates/template', methods=['GET'])
@require_permission('fx.manage')
def admin_fx_rates_template():
    """환율 일괄 업로드용 엑셀 양식(.xlsx) 다운로드.

    쿼리: ?year=YYYY-NQ  (선택)
      · 지정 시: 그 분기에 저장된 환율을 prefill. 데이터 없으면 헤더만.
      · 미지정: 헤더만 (빈 양식).

    시트:
      · 당기환율  — A=통화코드, B=Spot Rate, C=Avg Rate (2행부터 데이터)
      · 전기환율  — 동일 양식. 최초연도(WCE_FIRST_YEAR)에서만 업로드 시 반영.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    year = (request.args.get('year') or '').strip()
    current_rows, prior_rows = [], []
    suffix = ''
    if year and _valid_fx_year(year):
        cur = _get_current_fx_for_period(year) or {}
        pri = _get_prior_fx_for_period(year) or {}
        for k in sorted(cur.keys()):
            current_rows.append((k, cur[k].get('spot'), cur[k].get('avg')))
        for k in sorted(pri.keys()):
            prior_rows.append((k, pri[k].get('spot'), pri[k].get('avg')))
        suffix = f'_{year}'

    wb = Workbook()
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', fgColor='1F3864')
    center = Alignment(horizontal='center', vertical='center')

    def _build_sheet(ws, title, rows):
        ws.title = title
        ws['A1'] = '통화코드'
        ws['B1'] = 'Spot Rate'
        ws['C1'] = 'Avg Rate'
        for col in ('A1', 'B1', 'C1'):
            ws[col].font = header_font
            ws[col].fill = header_fill
            ws[col].alignment = center
        ws.column_dimensions['A'].width = 14
        ws.column_dimensions['B'].width = 16
        ws.column_dimensions['C'].width = 16
        for i, (cur, spot, avg) in enumerate(rows, start=2):
            ws.cell(i, 1).value = cur
            ws.cell(i, 2).value = spot
            ws.cell(i, 3).value = avg
        ws.freeze_panes = 'A2'

    _build_sheet(wb.active, '당기환율', current_rows)
    _build_sheet(wb.create_sheet(), '전기환율', prior_rows)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=f'환율_업로드양식{suffix}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


@app.route('/admin/fx-rates/<year>/upload', methods=['POST'])
@require_permission('fx.manage')
def admin_fx_rates_upload(year):
    """엑셀 양식으로 환율 일괄 업로드.

    - 시트명에 '당기' 또는 'current' 포함 → 당기 환율로 저장
    - 시트명에 '전기' 또는 'prior'  포함 → 전기 환율로 저장 (WCE_FIRST_YEAR만 반영)
    - 칼럼: A=통화코드, B=Spot, C=Avg (1행 헤더, 2행부터 데이터)
    - 빈 값은 무시하고, 둘 다 비어 있으면 해당 통화는 스킵
    - 기존 저장값은 업로드 분으로 **대체**됨
    """
    if not _valid_fx_year(year):
        return jsonify({'error': '유효하지 않은 기간'}), 400
    if _is_locked(year):
        return jsonify({'error': f'{year} 결산기간은 마감되어 환율을 업로드할 수 없습니다. '
                                 f'(수정하려면 결산기간 관리에서 마감 해제)'}), 403

    file = request.files.get('file')
    if not file or not file.filename:
        return jsonify({'error': '파일이 첨부되지 않았습니다.'}), 400
    if not file.filename.lower().endswith(('.xlsx', '.xlsm')):
        return jsonify({'error': '엑셀(.xlsx/.xlsm) 파일만 업로드 가능합니다.'}), 400

    def _to_float(v):
        if v in (None, ''):
            return None
        try:
            return float(str(v).replace(',', '').strip())
        except Exception:
            return None

    try:
        from openpyxl import load_workbook as _lw
        wb = _lw(file, data_only=True, read_only=True)
    except Exception as e:
        return jsonify({'error': f'엑셀 파일을 열 수 없습니다: {e}'}), 400

    def _parse_sheet(ws):
        out = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row:
                continue
            cur = row[0]
            if cur is None:
                continue
            key = str(cur).strip().upper()
            if not key or key == 'KRW' or key == '통화코드':
                continue
            spot = _to_float(row[1] if len(row) > 1 else None)
            avg  = _to_float(row[2] if len(row) > 2 else None)
            if spot is None and avg is None:
                continue
            out[key] = {'spot': spot, 'avg': avg}
        return out

    current_in, prior_in = {}, {}
    found_current = False
    found_prior = False
    for sn in wb.sheetnames:
        low = sn.lower()
        if ('당기' in sn) or ('current' in low):
            current_in = _parse_sheet(wb[sn])
            found_current = True
        elif ('전기' in sn) or ('prior' in low):
            prior_in = _parse_sheet(wb[sn])
            found_prior = True

    # 시트명이 규칙에 안 맞으면 첫 시트를 당기로 처리
    if not found_current and not found_prior and wb.sheetnames:
        current_in = _parse_sheet(wb[wb.sheetnames[0]])

    fx_all = _load_fx_rates()
    if year not in fx_all:
        fx_all[year] = {}
    fx_all[year]['current'] = current_in

    saved_prior = 0
    if year == WCE_FIRST_YEAR and prior_in:
        fx_all[year]['prior'] = prior_in
        saved_prior = len(prior_in)

    _save_fx_rates(fx_all)
    return jsonify({
        'ok': True,
        'year': year,
        'currencies_saved': len(current_in),
        'prior_saved': saved_prior,
        'is_first_year': (year == WCE_FIRST_YEAR),
    })


# ─── 회사 마스터 관리 라우트 (관리자 전용) ────────────────────────────────────
# 업로드 대상 회사목록 + 회사별 통화 + 통화별 적용 환율을 한 화면에서 관리.

@app.route('/admin/company-master')
@admin_required
def admin_company_master_page():
    """회사 마스터 관리 화면."""
    uname = session.get('username')
    return render_template('admin_company_master.html',
                           username=uname,
                           is_admin=_is_admin(uname))


@app.route('/admin/settlement')
@login_required
def admin_settlement_page():
    """결산관리 — 결산기간(연도·분기) 관리 + 환율 관리(예정 통합)."""
    uname = session.get('username')
    if not (_has_permission(uname, 'years.manage') or _has_permission(uname, 'fx.manage')):
        return '결산관리 권한이 없습니다.', 403
    return render_template('admin_settlement.html',
                           username=uname,
                           is_admin=_is_admin(uname),
                           periods=list(YEARS_DATA.get('years', [])),
                           current_period=YEARS_DATA.get('default'),
                           locked=list(YEARS_DATA.get('locked', [])))


@app.route('/admin/company-master/data', methods=['GET'])
@admin_required
def admin_company_master_data():
    """회사 마스터 + (분기 지정 시) 그 분기의 통화별 당기 환율 번들 반환."""
    year = (request.args.get('year') or '').strip()
    companies = list(_load_company_master().get('companies') or [])

    resp = {'companies': companies, 'year': year, 'valid': False}
    if year and _valid_fx_year(year):
        current_rates = _get_current_fx_for_period(year)
        co_curs = {(c.get('currency') or '').strip().upper()
                   for c in companies if (c.get('currency') or '').strip()}
        pkg_curs = set(_get_currencies_from_packages(year))
        all_currencies = sorted(
            (co_curs | pkg_curs | set(current_rates.keys())) - {'KRW', ''}
        )
        resp.update({
            'valid': True,
            'current_rates': current_rates,
            'all_currencies': all_currencies,
        })
    return jsonify(resp)


@app.route('/admin/company-master', methods=['POST'])
@admin_required
def admin_company_master_save():
    """회사 목록(이름·통화·활성) 저장."""
    payload = request.get_json(silent=True) or {}
    companies = payload.get('companies')
    if not isinstance(companies, list):
        return jsonify({'error': '회사 목록 형식이 올바르지 않습니다.'}), 400
    saved = _save_company_master(companies)
    return jsonify({'ok': True, 'count': len(saved)})


@app.route('/admin/company-master/rates', methods=['POST'])
@admin_required
def admin_company_master_save_rates():
    """선택 분기의 '당기(current)' 통화별 환율만 저장 — prior 는 건드리지 않음.
    (전기/최초연도 환율은 기존 환율관리 모달에서 별도 처리)
    """
    year = (request.args.get('year') or '').strip()
    if not _valid_fx_year(year):
        return jsonify({'error': '유효하지 않은 기간'}), 400
    payload = request.get_json(silent=True) or {}

    def _to_float(v):
        if v in (None, ''):
            return None
        try:
            return float(str(v).replace(',', '').strip())
        except Exception:
            return None

    fx_all = _load_fx_rates()
    fx_all.setdefault(year, {})
    new_current = {}
    for cur_key, rates in (payload.get('current') or {}).items():
        key = str(cur_key).strip().upper()
        if not key or key == 'KRW':
            continue
        spot = _to_float((rates or {}).get('spot'))
        avg = _to_float((rates or {}).get('avg'))
        if spot is not None or avg is not None:
            new_current[key] = {'spot': spot, 'avg': avg}
    fx_all[year]['current'] = new_current
    _save_fx_rates(fx_all)
    return jsonify({'ok': True, 'count': len(new_current)})


# ─── 결산연도 관리 ────────────────────────────────────────────────────────────

PERIOD_RE = re.compile(r'^(\d{4})-([1-4])Q$')


def _period_sort_key(p):
    """'2024-3Q' → (2024, 3). 형식 맞지 않으면 (0,0)."""
    m = PERIOD_RE.match(p or '')
    if not m:
        return (0, 0)
    return (int(m.group(1)), int(m.group(2)))


def _load_years():
    """years_config.json 로드. 없으면 현재연도 1분기로 생성.
    기존 순수 연도값('2024' 등)은 '2024-1Q'로 자동 마이그레이션.
    """
    import datetime
    default_period = f'{datetime.datetime.now().year}-1Q'

    if not YEARS_FILE.exists():
        data = {'years': [default_period], 'default': default_period, 'locked': []}
        with open(YEARS_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        return data

    with open(YEARS_FILE, 'r', encoding='utf-8') as f:
        data = json.load(f)
    data.setdefault('years', [])
    data.setdefault('locked', [])
    data.setdefault('fx_only_years', [])

    # 구 형식(순수 연도) → 분기 형식 마이그레이션
    migrated = False
    new_years = []
    for y in data['years']:
        if PERIOD_RE.match(y):
            new_years.append(y)
        elif re.fullmatch(r'\d{4}', str(y)):
            new_years.append(f'{y}-1Q')
            migrated = True
        else:
            new_years.append(y)
    data['years'] = sorted(set(new_years), key=_period_sort_key, reverse=True)

    if data.get('default') and re.fullmatch(r'\d{4}', str(data['default'])):
        data['default'] = f'{data["default"]}-1Q'
        migrated = True
    if not data.get('default'):
        data['default'] = data['years'][0] if data['years'] else None

    if migrated:
        with open(YEARS_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        print('[시작] 결산연도 데이터를 분기 형식으로 마이그레이션 완료')

    return data


def _save_years():
    with _years_filelock:
        _atomic_write_json(YEARS_FILE, YEARS_DATA)


YEARS_DATA = _load_years()


# ─── WCE 본사 입력값 (132행 이후 6개 테이블) 저장소 ───────────────────────────

WCE_FIRST_YEAR = '2025-4Q'  # 시스템 운영 시작 분기 — 이 분기는 기초금액 수기 입력


def _wce_key(year, company):
    return f'{year}::{company}'


def _prior_q4_period(year):
    """현재 year의 '전년도 4분기' 기간 문자열 반환. 첫해이거나 형식 오류면 None."""
    if year == WCE_FIRST_YEAR:
        return None
    m = PERIOD_RE.match(year or '')
    if not m:
        return None
    return f'{int(m.group(1)) - 1}-4Q'


def _prior_same_q_period(year):
    """현재 year의 '전년도 동기' 기간 문자열 반환. 예: '2026-1Q' → '2025-1Q'.
    회사별 전기비교 출력물(동기 매칭) 전용. WCE_FIRST_YEAR도 동일 규칙으로 산출.
    형식 오류면 None.
    """
    m = PERIOD_RE.match(year or '')
    if not m:
        return None
    return f"{int(m.group(1)) - 1}-{m.group(2)}Q"


def _get_same_q_fx_for_period(year):
    """회사별 전기비교 전용: 전년 동기에 등록된 'current' 환율을 반환.
    없으면 빈 dict. 비교용 보조분기(fx_only_years)에 입력된 환율을 가져오는 경로.
    """
    prior_same = _prior_same_q_period(year)
    if not prior_same:
        return {}
    return (_load_fx_rates().get(prior_same) or {}).get('current') or {}


def _find_uploaded_for(year, company):
    """주어진 (year, company)의 업로드 파일 entry 반환.
    동일 (year, company)에 여러 파일이 있으면 **가장 최근 업로드** 반환.
    없으면 None.
    """
    target = _norm_company_name(company)
    matches = [
        f for f in uploaded_files
        if f.get('year') == year
        and _norm_company_name(f.get('company', '')) == target
    ]
    if not matches:
        return None
    matches.sort(key=lambda f: f.get('uploaded_at') or '', reverse=True)
    return matches[0]


def _wce_local_full_for(year, company):
    """업로드 파일에서 wce_local_full(현지통화 raw 값) + currency + fx_avg 반환.
    반환: {'local': {tid: {code: {label: value}}}, 'currency': str, 'fx_avg': float, 'source_file': str|None}

    환율 우선순위:
      1) 중앙 환율 관리(fx_rates.json)에 설정된 당기 Avg Rate
      2) 패키지 파일에서 추출한 avg_rate
    """
    f = _find_uploaded_for(year, company)
    if not f:
        return {'local': {}, 'currency': None, 'fx_avg': None, 'source_file': None}
    ex = f.get('extracted') or {}
    currency = ex.get('currency')
    fx_avg = ex.get('fx_avg')

    # 중앙 관리 환율이 설정되어 있으면 우선 사용
    if currency and currency.upper() != 'KRW':
        central = _get_current_fx_for_period(year).get(currency.upper())
        if central and central.get('avg'):
            fx_avg = central['avg']

    return {
        'local': ex.get('wce_local_full') or {},
        'currency': currency,
        'fx_avg': fx_avg,
        'source_file': f.get('original_name'),
    }


def _lookup_local(local_data, schema_table_id, schema_code, schema_row_key):
    """schema 키로 로컬값 조회 (코드/라벨 별칭 자동 적용)."""
    tid = str(schema_table_id)
    local_code = wce_to_local_code(schema_code)
    local_label = wce_to_local_label(schema_row_key)
    return ((local_data.get(tid) or {}).get(local_code, {}) or {}).get(local_label, 0) or 0


def _wce_auto_re_cells_for(year, company):
    """자동 채움 셀의 KRW 환산값 반환.
    구조: {code: {row_key: krw_val}}.

    적용 대상:
      - 5번 이익잉여금: 당기순이익 / 보험수리적손익 / R/E조정
        · 행 합계 3500105(col 7) 우선, 없으면 3500104(col 6 Unappropriated) 폴백
      - 6번 비지배지분: 당기순이익 / 보험수리적손익
        · 단일 컬럼 FS32000000 (로컬 3600101)

    신규: wce_local_full × fx_avg 우선. 레거시: wce_local_re 폴백.
    """
    info = _wce_local_full_for(year, company)
    local = info['local']
    fx_avg = info['fx_avg'] or 0
    if local and fx_avg:
        out = {}

        # 당기순이익은 환산된 손익계산서(PL 4700004 = 지배+비지배 총액)에서 가져온다.
        # 로컬×환율로 재계산하면 개별 반올림된 PL과 단수차이가 날 수 있으므로,
        # 자본변동표가 손익계산서와 정확히 맞물리도록 PL 총액을 기준으로 삼는다.
        pl_ni_total = None
        _uf = _find_uploaded_for(year, company)
        if _uf:
            _pl = ((_uf.get('extracted') or {}).get('sheets') or {}).get('PL_MF') or {}
            _ni = _pl.get('4700004')
            if isinstance(_ni, dict) and isinstance(_ni.get('value'), (int, float)):
                pl_ni_total = float(_ni['value'])

        # 6번 비지배지분(NCI) — 로컬×환율 반올림.
        # 당기순이익은 PL 총액에서 지배분을 빼는 데 쓰므로 먼저 산출.
        t6 = wce_get_table(6)
        nci_ni = 0.0
        for row_key in ('당기순이익', '보험수리적손익'):
            v = _lookup_local(local, 6, 'FS32000000', row_key)
            if v:
                conv = _round_krw(v * fx_avg)   # abs() 금지 — 음수(손실) 부호 유지
                if row_key == '당기순이익':
                    nci_ni = conv
                for col in t6['columns']:
                    code = col['code']
                    out.setdefault(code, {})[row_key] = conv

        # 5번 이익잉여금 당기순이익(지배분) → 3500105
        #   원칙: 환산 PL 당기순이익 총액 − 비지배 당기순이익  → 손익계산서와 정확히 일치
        #   PL을 못 읽는 옛 데이터는 로컬×환율(반올림)로 폴백.
        t5 = wce_get_table(5)
        if pl_ni_total is not None:
            owner_ni = _round_krw(pl_ni_total - nci_ni)
            fill_t5_ni = True
        else:
            local_owner = (_lookup_local(local, 5, '3500105', '당기순이익')
                           or _lookup_local(local, 5, '3500104', '당기순이익'))
            owner_ni = _round_krw((local_owner or 0) * fx_avg)
            fill_t5_ni = bool(local_owner)
        if fill_t5_ni:
            for col in t5['columns']:
                code = col['code']
                out.setdefault(code, {})['당기순이익'] = owner_ni if code == '3500105' else 0.0

        # 회계상 위치하면 안 되는 셀: 강제 0 + readonly 마킹
        # (이전에 자동으로 채워졌다가 wce_overrides.json에 잘못 저장된 값 정리용)
        T5_FORCE_ZERO = [
            ('3500105', '보험수리적손익'),    # 3500104에만 (수기 입력)
            ('3500105', '지분법이익잉여금'),  # 3500104에만 (수기 입력)
        ]
        for (code, rk) in T5_FORCE_ZERO:
            out.setdefault(code, {})[rk] = 0.0

        if out:
            return out
    # 레거시 폴백 (wce_local_re는 이미 KRW)
    f = _find_uploaded_for(year, company)
    re_data = ((f or {}).get('extracted') or {}).get('wce_local_re') or {}
    out = {}
    for row_key, code_dict in re_data.items():
        for code, val in (code_dict or {}).items():
            out.setdefault(code, {})[row_key] = val
    return out


def _apply_wce_to_aggregation(agg, year):
    """합산 결과의 자본 항목을 WCE 입력값으로 대체하고
    차대 불일치를 3400104(해외사업환산손익)로 자동 조정.

    적용 대상: WCE 데이터가 있는 회사만.
    미입력 회사는 기존 xlsm BS 값 그대로 유지.
    """
    wce_data = _load_wce()
    bs = agg['sheets'].get('BS', {})
    companies = agg.get('companies', [])

    # 수정된 코드 추적 (합계 재계산용)
    modified_codes = set()
    # 회사별 조정 내역 (응답에 포함)
    adj_log = []

    def _bs_val(code, company):
        return (bs.get(code, {}).get('by_company', {}).get(company, 0) or 0)

    def _set_bs_val(code, company, val):
        if code not in bs:
            bs[code] = {
                'kor': '', 'eng': '',
                'by_company': {c: 0 for c in companies},
                'compare_by_company': {c: 0 for c in companies},
                'total': 0, 'compare_total': 0,
            }
        bs[code].setdefault('by_company', {})[company] = val
        modified_codes.add(code)

    for company in companies:
        # _get_wce_for로 실시간 자동 채움(당기순이익·기초금액 합산 등) 적용된 데이터 사용
        # → 저장된 wce_overrides만 쓰면 자동값이 누락됨 (사용자가 페이지 열기만 하고 저장 안 한 경우)
        wce_full = _get_wce_for(year, company)
        wce_tables_data = wce_full['tables']

        # 의미있는 WCE 값이 있는지 검사 (저장값 + 자동값 모두 0이면 패키지 BS 그대로 사용)
        has_meaningful_data = any(
            v
            for tid_data in wce_tables_data.values()
            for code_data in tid_data.values()
            for v in code_data.values()
            if v
        )
        if not has_meaningful_data:
            continue

        # ① 각 테이블의 기말 잔액 계산 {code: value}
        wce_endings = {}
        for t in WCE_TABLES:
            tid = str(t['id'])
            endings = _compute_table_ending(t, wce_tables_data.get(tid) or {})
            for col in t['columns']:
                wce_endings[col['code']] = endings.get(col['code'], 0)

        # ② 차대 조정: Assets - Liabilities - WCE자본총계 → 3400104에 반영
        assets           = _bs_val('1000000', company)
        liab             = _bs_val('2000000', company)
        wce_equity_total = sum(wce_endings.values())
        adj              = assets - liab - wce_equity_total

        wce_endings['3400104'] = wce_endings.get('3400104', 0) + adj

        # ③ BS leaf 코드 업데이트
        # WCE 내부 코드(FS32000000=비지배지분)는 BS의 실제 코드(3600101)로 매핑
        WCE_TO_BS_CODE = {'FS32000000': '3600101'}
        for code, val in wce_endings.items():
            bs_code = WCE_TO_BS_CODE.get(code, code)
            _set_bs_val(bs_code, company, val)

        # ④ 자본 소계 코드 재계산 (3100000, 3200000 …)
        for group_code, children in WCE_EQUITY_GROUPS.items():
            group_val = sum(wce_endings.get(c, _bs_val(c, company)) for c in children)
            _set_bs_val(group_code, company, group_val)

        # ⑤ 자본총계(3000000) = 모든 leaf 합 (조정 후)
        equity_total_adj = sum(wce_endings.values())
        _set_bs_val('3000000', company, equity_total_adj)

        adj_log.append({
            'company': company,
            'assets': assets,
            'liabilities': liab,
            'wce_equity_before': wce_equity_total,
            'adjustment_3400104': adj,
            'equity_after': equity_total_adj,
            'balanced': abs(assets - liab - equity_total_adj) < 1,
        })

    # ⑥ 수정된 코드의 합계(total) 재계산
    for code in modified_codes:
        if code in bs:
            bs[code]['total'] = sum(v for v in bs[code].get('by_company', {}).values() if v)

    agg['sheets']['BS'] = bs
    agg['wce_adj_log'] = adj_log
    return agg


def _compute_wce_missing(local_data, fx_avg, current_tables):
    """현지값(×환율 추정 KRW) 대비 환산값(저장된 KRW) 미입력 셀 계산.
    - 로컬 != 0 인데 저장된 환산값 == 0 인 셀을 missing 으로 카운트
    - 자동 채워지는 셀(기초금액·자동 RE)은 제외
    반환: {'count': int, 'cells': [{'table_id', 'code', 'row_key', 'local'}]}
    """
    if not local_data or not fx_avg:
        return {'count': 0, 'cells': []}

    # 자동 셀 키 — 항상 자동 채워지므로 미입력 검출에서 제외
    # 5번: 당기순이익만 자동 (보험수리적손익·지분법이익잉여금은 수기 입력)
    AUTO_RE_ROWS_T5 = {'당기순이익'}
    AUTO_RE_ROWS_T6 = {'당기순이익', '보험수리적손익'}

    missing = []
    for t in WCE_TABLES:
        tid = str(t['id'])
        for col in t['columns']:
            code = col['code']
            for row in t['rows']:
                rk = row['key']
                # 자동 채움 행 제외
                if rk == '기초금액':
                    continue
                if tid == '5' and rk in AUTO_RE_ROWS_T5:
                    continue
                if tid == '6' and rk in AUTO_RE_ROWS_T6:
                    continue
                # 환산효과 같은 KRW-only 행은 로컬에 없을 수 있음 — 스킵
                if rk == '환산효과':
                    continue

                local_v = _lookup_local(local_data, t['id'], code, rk)
                converted_v = (((current_tables.get(tid) or {}).get(code) or {}).get(rk, 0)) or 0
                if not local_v:
                    # 해외사업환산손익은 자동 환산조정으로 KRW만 채워지는 게 정상 — 이상 아님
                    if rk == '해외사업환산손익':
                        continue
                    # 로컬 값이 없는데 KRW 환산값만 있으면 이상 (불일치)
                    if abs(converted_v) >= 0.5:
                        missing.append({
                            'table_id': tid,
                            'code': code,
                            'row_key': rk,
                            'local': local_v,
                            'converted': converted_v,
                            'kind': 'krw_only',
                        })
                    continue
                if abs(converted_v) < 0.5:  # 로컬은 있는데 KRW 환산값이 비어있음
                    missing.append({
                        'table_id': tid,
                        'code': code,
                        'row_key': rk,
                        'local': local_v,
                        'kind': 'missing_krw',
                    })
    return {'count': len(missing), 'cells': missing}


def _compute_table_ending(table_def, table_data):
    """저장된 테이블 데이터로부터 코드별 기말금액(=기초+증감+환산효과) 계산.
    환산효과는 최초연도 공시금액 정렬 등 수기 단수 조정용으로 기말에 반영된다
    (평소 0이므로 영향 없음). 반환: {code: ending_value}
    """
    out = {}
    for col in table_def['columns']:
        code = col['code']
        ending = 0
        for r in table_def['rows']:
            v = (table_data.get(code) or {}).get(r['key'], 0) or 0
            ending += float(v)
        out[code] = ending
    return out


def _load_wce():
    """wce_overrides.json 전체 로드. 없으면 빈 dict."""
    if not WCE_FILE.exists():
        return {}
    try:
        with _wce_filelock:
            with open(WCE_FILE, 'r', encoding='utf-8') as fp:
                return json.load(fp)
    except Exception as e:
        print(f'[경고] WCE 로드 실패: {e}')
        return {}


def _save_wce(data):
    with _wce_filelock:
        _atomic_write_json(WCE_FILE, data)


# ─── 환율 중앙 관리 ─────────────────────────────────────────────────────────

def _load_fx_rates():
    """fx_rates.json 전체 로드. 없으면 빈 dict."""
    if not FX_RATES_FILE.exists():
        return {}
    try:
        with _fx_rates_filelock:
            with open(FX_RATES_FILE, 'r', encoding='utf-8') as fp:
                return json.load(fp)
    except Exception as e:
        print(f'[경고] FX rates 로드 실패: {e}')
        return {}


def _save_fx_rates(data):
    with _fx_rates_filelock:
        _atomic_write_json(FX_RATES_FILE, data)


def _get_current_fx_for_period(year):
    """{currency: {spot, avg}} 반환 (당기 환율)."""
    return (_load_fx_rates().get(year) or {}).get('current') or {}


def _get_prior_fx_for_period(year):
    """{currency: {spot, avg}} 반환 (전기 환율).
    - WCE_FIRST_YEAR: fx_rates.json에 수동 저장된 'prior' 섹션 사용
    - 그 외: 전년도 4Q의 'current' 섹션을 자동으로 가져옴
    """
    fx = _load_fx_rates()
    if year == WCE_FIRST_YEAR:
        return (fx.get(year) or {}).get('prior') or {}
    prior_year = _prior_q4_period(year)
    if prior_year:
        return (fx.get(prior_year) or {}).get('current') or {}
    return {}


def _known_currencies_before(year):
    """해당 기간 이전에 한 번이라도 환율을 등록한 통화들.

    저장 시 값이 빈 통화는 아예 기록되지 않아, 직전 분기만 보면 한 분기만
    비워도 목록에서 사라진다. 이전 기간 전체를 모아 한 번 쓴 통화는 다음
    분기 기본 목록에 계속 남게 한다.
    """
    out = set()
    for period, sections in (_load_fx_rates() or {}).items():
        if not isinstance(sections, dict) or str(period) >= str(year):
            continue
        for key in ('current', 'prior'):
            out |= {str(c).strip().upper() for c in (sections.get(key) or {})}
    return {c for c in out if c and c != 'KRW'}


def _get_currencies_from_packages(year):
    """업로드된 패키지에서 해당 연도의 비-KRW 통화 목록 수집."""
    currencies = set()
    for f in uploaded_files:
        if f.get('year') != year:
            continue
        cur = (f.get('extracted') or {}).get('currency')
        if cur and cur.upper() != 'KRW':
            currencies.add(cur.upper())
    return sorted(currencies)


def _get_central_rates_for(year, currency):
    """특정 (연도, 통화)의 중앙 환율 dict 반환.

    반환: {'avg', 'spot_current', 'spot_prior', 'avg_prior'} 또는 None
    - 통화가 KRW면 None (환산 불필요, 1.0)
    - 중앙 환율에 아무것도 입력 안 됐으면 None (패키지 환율 사용)
    """
    if not currency or currency.upper() == 'KRW':
        return None
    cur_key = currency.upper()
    cur = _get_current_fx_for_period(year).get(cur_key) or {}
    pri = _get_prior_fx_for_period(year).get(cur_key) or {}
    rates = {
        'avg':          cur.get('avg'),
        'spot_current': cur.get('spot'),
        'spot_prior':   pri.get('spot'),
        'avg_prior':    pri.get('avg'),
    }
    if any(v is not None for v in rates.values()):
        return rates
    return None


# ─── 회사 마스터(업로드 대상 회사 + 회사별 통화) ──────────────────────────────
# 업로드 대상 회사 목록과 각 회사가 사용하는 통화를 한 곳에서 관리한다.
# 환율 값 자체는 기존 fx_rates.json(통화별·기간별)에 그대로 보관하고,
# 회사 → 통화 → 환율로 연결한다 (같은 통화 회사는 같은 환율을 공유).
COMPANY_MASTER_FILE = Path('company_master.json')
_company_master_filelock = threading.Lock()


def _seed_company_master():
    """company_master.json 최초 생성용 시드.
    1) 필수제출회사리스트.xlsx 의 회사명으로 목록 구성
    2) 회사별 통화는 업로드된 패키지(extracted.currency)에서 추정 (없으면 빈값)
    """
    cur_by_norm = {}
    for f in sorted(uploaded_files, key=lambda x: x.get('uploaded_at') or ''):
        co = (f.get('company') or '').strip()
        cur = ((f.get('extracted') or {}).get('currency') or '').strip().upper()
        if co and cur:
            cur_by_norm[_norm_company_name(co)] = cur     # 최신 업로드가 덮어씀

    names, seen = [], set()
    req_file = Path('필수제출회사리스트.xlsx')
    if req_file.exists():
        try:
            from openpyxl import load_workbook as _lw
            wb = _lw(str(req_file), data_only=True, read_only=True)
            for row in wb.active.iter_rows(values_only=True):
                co = str(row[0]).strip() if row and row[0] not in (None, '') else ''
                if not co or 'COMPANY' in co.upper():
                    continue
                key = _norm_company_name(co)
                if key and key not in seen:
                    seen.add(key)
                    names.append(co)
            wb.close()
        except Exception:
            pass

    companies = [
        {'name': n, 'currency': cur_by_norm.get(_norm_company_name(n), ''), 'active': True}
        for n in names
    ]
    return {'companies': companies}


def _save_company_master(companies):
    """회사 마스터 저장. companies: [{name, currency, active, since, py_basis}]. 중복 회사명은 병합.
    since:    'YYYY-NQ' — 이 분기부터 제출대상(마감현황)에 포함. 비우면 항상 포함.
    py_basis: 배포용파일의 전기금액(PY) 기준.
              'auto'(기본) — 전년 패키지에서 추출, 자료 없으면 배포 차단.
              'none'       — 신설법인, 전년 자료가 없으면 PY 공란으로 배포 허용.
    """
    clean, seen = [], set()
    for c in (companies or []):
        if not isinstance(c, dict):
            continue
        name = str(c.get('name') or '').strip()
        if not name:
            continue
        key = _norm_company_name(name)
        if key in seen:
            continue
        seen.add(key)
        since = str(c.get('since') or '').strip().upper()
        if since and not PERIOD_RE.match(since):
            since = ''   # 형식(YYYY-NQ) 아니면 무시
        py_basis = str(c.get('py_basis') or 'auto').strip().lower()
        if py_basis not in ('auto', 'none'):
            py_basis = 'auto'
        clean.append({
            'name': name,
            'currency': str(c.get('currency') or '').strip().upper(),
            'active': bool(c.get('active', True)),
            'since': since,
            'py_basis': py_basis,
        })
    with _company_master_filelock:
        _atomic_write_json(COMPANY_MASTER_FILE, {'companies': clean})
    return clean


def _load_company_master():
    """회사 마스터 로드. 파일이 없으면 시드를 만들어 저장한 뒤 반환."""
    if not COMPANY_MASTER_FILE.exists():
        seeded = _seed_company_master()
        try:
            _save_company_master(seeded.get('companies') or [])
        except Exception:
            pass
        return seeded
    try:
        with _company_master_filelock:
            with open(COMPANY_MASTER_FILE, 'r', encoding='utf-8') as fp:
                data = json.load(fp) or {}
        if not isinstance(data, dict):
            data = {}
        data.setdefault('companies', [])
        return data
    except Exception as e:
        print(f'[경고] 회사 마스터 로드 실패: {e}')
        return {'companies': []}


def _company_required_names(active_only=True):
    """업로드 대상(필수제출) 회사명 목록 — 마스터 기준."""
    out = []
    for c in _load_company_master().get('companies') or []:
        if active_only and not c.get('active', True):
            continue
        n = (c.get('name') or '').strip()
        if n:
            out.append(n)
    return out


def _company_currency_map():
    """{norm_company_name: currency} — 마스터에 지정된 회사별 통화."""
    m = {}
    for c in _load_company_master().get('companies') or []:
        n = _norm_company_name(c.get('name') or '')
        cur = (c.get('currency') or '').strip().upper()
        if n and cur:
            m[n] = cur
    return m


def _get_wce_for(year, company):
    """특정 (연도, 회사)의 입력값 반환. 없으면 빈 구조.
    첫해(WCE_FIRST_YEAR)가 아니면 각 테이블의 '기초금액'을 전년 4분기 기말금액으로 덮어쓴다.
    또한 prior_meta(전년 Q4 입력 상태)도 함께 반환.
    """
    data = _load_wce()
    rec = data.get(_wce_key(year, company)) or {}
    tables = rec.get('tables') or wce_empty_overrides()

    is_first_year = (year == WCE_FIRST_YEAR)
    prior_year = _prior_q4_period(year)
    prior_meta = None

    # 신규 편입 회사 감지: 전년 분기에 패키지 파일 자체가 없으면 신규
    is_new_company = False
    if not is_first_year and prior_year:
        target_norm = _norm_company_name(company)
        prior_has_pkg = any(
            f.get('year') == prior_year
            and _norm_company_name(f.get('company', '')) == target_norm
            for f in uploaded_files
        )
        is_new_company = not prior_has_pkg

    # 신규 편입 회사는 prior 자동 채움 스킵 (전년 패키지 파일 없으니 prior 데이터가 신뢰 불가)
    if not is_first_year and prior_year and not is_new_company:
        prior_rec = data.get(_wce_key(prior_year, company))
        if prior_rec:
            prior_meta = {
                'year': prior_year,
                'updated_at': prior_rec.get('updated_at'),
                'updated_by': prior_rec.get('updated_by'),
                'has_data': True,
            }
            prior_tables = prior_rec.get('tables') or {}

            # 전년 시점의 자동 채움(당기순이익 등)을 prior_tables에 덮어씌움
            # → 저장값이 옛 환율 기반이더라도 항상 최신 환율 기준으로 기말 계산
            prior_auto = _wce_auto_re_cells_for(prior_year, company)
            if prior_auto:
                _code_to_tid = {col['code']: str(t['id']) for t in WCE_TABLES for col in t['columns']}
                for code, row_dict in prior_auto.items():
                    tid = _code_to_tid.get(code)
                    if not tid: continue
                    prior_tables.setdefault(tid, {})
                    prior_tables[tid].setdefault(code, {})
                    for row_key, val in row_dict.items():
                        prior_tables[tid][code][row_key] = val

            # 각 테이블의 기초금액을 전년 Q4 기말로 덮어쓰기
            # (단 자동값이 0이면 사용자 저장값 보존 — 빈 prior 데이터로 사용자 입력이 덮어써지는 것 방지)
            for t in WCE_TABLES:
                tid = str(t['id'])
                prior_table_data = prior_tables.get(tid) or {}
                endings = _compute_table_ending(t, prior_table_data)
                tables.setdefault(tid, {})
                for col in t['columns']:
                    code = col['code']
                    tables[tid].setdefault(code, {row['key']: 0 for row in t['rows']})
                    auto_beginning = endings.get(code, 0)
                    if auto_beginning:
                        tables[tid][code]['기초금액'] = auto_beginning
                    # else: 자동값 0이면 saved 또는 사용자 입력값 보존

            # 5번 이익잉여금 특별 처리:
            #   당기순이익(3500105)은 연도 마감 시 Unappropriated R/E(3500104)로 이체
            #   → 차기 3500104 기초 = 전년 3500104 기말 + 전년 3500105 기말
            #   → 차기 3500105 기초 = 0
            if '5' in tables:
                prior_t5 = prior_tables.get('5') or {}
                t5_endings = _compute_table_ending(wce_get_table(5), prior_t5)
                merged_104 = (t5_endings.get('3500104', 0) or 0) + (t5_endings.get('3500105', 0) or 0)
                t5_def = wce_get_table(5)
                tables['5'].setdefault('3500104', {row['key']: 0 for row in t5_def['rows']})
                tables['5'].setdefault('3500105', {row['key']: 0 for row in t5_def['rows']})
                if merged_104:
                    tables['5']['3500104']['기초금액'] = merged_104
                tables['5']['3500105']['기초금액'] = 0  # Current Net Income 기초는 항상 0
        else:
            prior_meta = {'year': prior_year, 'has_data': False}

    # 자동 채우기: 5번 이익잉여금(당기순이익/보험수리적손익/R/E조정) + 6번 비지배지분(당기순이익/보험수리적손익)
    auto_re = _wce_auto_re_cells_for(year, company)
    auto_cells = []  # [(table_id_str, code, row_key)] — 템플릿에서 readonly 표시용
    if auto_re:
        # 코드 → 테이블 ID 매핑 (스키마에서 동적으로 구성)
        code_to_tid = {}
        for t in WCE_TABLES:
            for col in t['columns']:
                code_to_tid[col['code']] = str(t['id'])

        # 자동 셀 덮어쓰기
        for code, row_dict in auto_re.items():
            tid = code_to_tid.get(code)
            if not tid:
                continue  # 알 수 없는 코드는 스킵
            t = wce_get_table(int(tid))
            tables.setdefault(tid, {})
            tables[tid].setdefault(code, {row['key']: 0 for row in t['rows']})
            for row_key, val in row_dict.items():
                tables[tid][code][row_key] = val
                auto_cells.append((tid, code, row_key))

    # 로컬(현지통화) 값 + 환율 정보
    local_info = _wce_local_full_for(year, company)
    auto_re_meta = {
        'has_data': bool(auto_re),
        'company': company,
        'year': year,
        'source_file': local_info.get('source_file') if auto_re else None,
    }

    # 셀별 로컬값 lookup 사전 (template에서 빠른 조회)
    local_lookup = {}
    if local_info['local']:
        for t in WCE_TABLES:
            tid = str(t['id'])
            for col in t['columns']:
                for row in t['rows']:
                    v = _lookup_local(local_info['local'], t['id'], col['code'], row['key'])
                    if v:
                        local_lookup[f'{tid}:{col["code"]}:{row["key"]}'] = v

    # KRW 법인(적용환율=1): 환산값(KRW)은 현지통화와 항상 같아야 하므로,
    # 현지통화 값이 있는 셀의 환산값을 자동으로 현지통화와 동일하게 채우고
    # 자동 셀(readonly)로 표시한다. (이미 자동인 기초금액·당기순이익 등은 그대로 둠.)
    _cur = (local_info.get('currency') or '').upper()
    if _cur == 'KRW' and local_lookup:
        _auto_set = {f'{tid}:{code}:{rk}' for (tid, code, rk) in auto_cells}
        for cell_key, lv in local_lookup.items():
            if cell_key in _auto_set:
                continue
            tid, code, rk = cell_key.split(':', 2)
            tables.setdefault(tid, {}).setdefault(code, {})[rk] = lv
            auto_cells.append((tid, code, rk))

    # 미입력 검출 (로컬 != 0, 환산값 == 0)
    missing = _compute_wce_missing(local_info['local'], local_info['fx_avg'], tables)

    return {
        'tables': tables,
        'summary': rec.get('summary') or {},
        'meta': ({'updated_at': rec.get('updated_at'),
                  'updated_by': rec.get('updated_by')} if rec else None),
        'is_first_year': is_first_year,
        'is_new_company': is_new_company,
        'prior_meta': prior_meta,
        'auto_cells': auto_cells,
        'auto_re_meta': auto_re_meta,
        'local_lookup': local_lookup,
        'currency': local_info.get('currency'),
        'fx_avg': local_info.get('fx_avg'),
        'missing': missing,
        'has_local': bool(local_info['local']),
    }


@app.route('/years', methods=['GET'])
@login_required
def list_years():
    return jsonify({
        'years': YEARS_DATA['years'],
        'default': YEARS_DATA.get('default'),
        'locked': YEARS_DATA.get('locked', []),
    })


def _is_locked(year):
    return year in (YEARS_DATA.get('locked') or [])


# ── 마감 전 분기 숫자 노출 제한 ──────────────────────────────────────────────
# 연결 대시보드·시계열·보고용 재무제표·주요 경영보고는 확정 숫자로 읽히므로,
# 마감 전 분기는 '결산이 마감되지 않았습니다'로 대신한다. 결산 작업 중 검증이
# 필요한 관리자·연결담당자(report.unclosed)는 잠정치를 볼 수 있다.
UNCLOSED_MSG = '결산이 마감되지 않았습니다.'


def _can_view_unclosed(uname):
    return _is_admin(uname) or _has_permission(uname, 'report.unclosed')


def _unclosed_status(period):
    """'closed' | 'provisional'(마감 전, 조회 가능) | 'blocked'(마감 전, 조회 불가)."""
    if _is_locked(period):
        return 'closed'
    return 'provisional' if _can_view_unclosed(session.get('username')) else 'blocked'


def _unclosed_json(period):
    """화면 데이터 API 용 — 차단 대상이면 안내 응답, 아니면 None."""
    if _unclosed_status(period) == 'blocked':
        return jsonify({'unclosed': True, 'period': period, 'message': UNCLOSED_MSG})
    return None


def _unclosed_file(period):
    """엑셀 다운로드 용 — 차단 대상이면 안내 문구 응답, 아니면 None."""
    if _unclosed_status(period) == 'blocked':
        return f'{period} {UNCLOSED_MSG}', 403
    return None


@app.route('/years/<year>/lock', methods=['POST'])
@admin_required
def lock_year(year):
    if year not in YEARS_DATA['years']:
        return jsonify({'error': '존재하지 않는 결산기간입니다.'}), 404
    locked = YEARS_DATA.setdefault('locked', [])
    if year not in locked:
        locked.append(year)
        _save_years()
    return jsonify({'ok': True, 'year': year, 'locked': True})


@app.route('/years/<year>/unlock', methods=['POST'])
@admin_required
def unlock_year(year):
    if year not in YEARS_DATA['years']:
        return jsonify({'error': '존재하지 않는 결산기간입니다.'}), 404
    locked = YEARS_DATA.setdefault('locked', [])
    if year in locked:
        locked.remove(year)
        _save_years()
    return jsonify({'ok': True, 'year': year, 'locked': False})


@app.route('/years', methods=['POST'])
@require_permission('years.manage')
def add_year():
    year_str = (request.form.get('year') or '').strip()
    quarter_str = (request.form.get('quarter') or '').strip()

    # 1) year+quarter 방식
    if year_str and quarter_str:
        if not re.fullmatch(r'\d{4}', year_str):
            return jsonify({'error': '연도는 4자리 숫자여야 합니다.'}), 400
        if quarter_str not in ('1', '2', '3', '4'):
            return jsonify({'error': '분기는 1~4 중 선택해야 합니다.'}), 400
        period = f'{year_str}-{quarter_str}Q'
    # 2) period 한 번에 전달하는 방식
    else:
        period = year_str
        if not PERIOD_RE.match(period):
            return jsonify({'error': '형식 오류: YYYY-NQ (예: 2024-1Q)'}), 400

    if period in YEARS_DATA['years']:
        return jsonify({'error': '이미 존재하는 결산기간입니다.'}), 400
    YEARS_DATA['years'].append(period)
    YEARS_DATA['years'].sort(key=_period_sort_key, reverse=True)
    if not YEARS_DATA.get('default'):
        YEARS_DATA['default'] = period
    _save_years()
    return jsonify({'ok': True, 'years': YEARS_DATA['years'], 'default': YEARS_DATA['default']})


@app.route('/years/<year>', methods=['DELETE'])
@require_permission('years.manage')
def delete_year(year):
    if year not in YEARS_DATA['years']:
        return jsonify({'error': '존재하지 않는 연도입니다.'}), 404
    if any(e.get('year') == year for e in uploaded_files):
        return jsonify({'error': '해당 연도에 업로드된 파일이 있어 삭제할 수 없습니다.'}), 400
    YEARS_DATA['years'].remove(year)
    if YEARS_DATA.get('default') == year:
        YEARS_DATA['default'] = YEARS_DATA['years'][0] if YEARS_DATA['years'] else None
    _save_years()
    return jsonify({'ok': True, 'years': YEARS_DATA['years'], 'default': YEARS_DATA.get('default')})


def _valid_year(y):
    return bool(y) and y in YEARS_DATA['years']


def _valid_fx_year(y):
    """환율 관리 전용 검증.
    결산기간(years) ∪ 비교용 보조분기(fx_only_years) 둘 다 허용.
    보조분기는 환율 입력만 가능하며 결산 흐름에는 노출되지 않는다.
    """
    if not y:
        return False
    return y in YEARS_DATA.get('years', []) or y in YEARS_DATA.get('fx_only_years', [])


def _norm_company_name(value):
    return re.sub(r'[\W_]+', '', str(value or '').casefold(), flags=re.UNICODE)


# ─── 상태 저장/복원 ──────────────────────────────────────────────────────────

def _atomic_write_json(path: Path, data, **dump_kw):
    """JSON을 임시 파일에 먼저 쓴 뒤 원자적으로 교체 (쓰기 도중 파일 손상 방지)."""
    tmp = path.with_suffix('.tmp')
    with open(tmp, 'w', encoding='utf-8') as fp:
        json.dump(data, fp, ensure_ascii=False, indent=2, default=str, **dump_kw)
    tmp.replace(path)  # os.replace() — 원자적 파일 교체


# 권한 카탈로그 자가 등록: _atomic_write_json(위) 정의 이후에 호출해야
# 최초 도입 권한을 저장할 때 NameError 가 나지 않는다.
_ensure_permission_catalog()


def _save_state_sync():
    """동기 저장 — 종료 직전 flush, 또는 백그라운드 쓰레드에서만 호출.

    - threading.Lock  : 동일 프로세스 내 동시 요청 직렬화
    - FileLock(.lock) : 복수 프로세스 간 배타 잠금 (timeout=10s)
    - 원자적 쓰기    : .tmp → rename 으로 부분 쓰기(JSON 손상) 원천 차단
    """
    with _state_threadlock:
        try:
            # uploaded_files는 mutable이므로 dump 도중 변경되지 않도록 얕은 복사
            snapshot = list(uploaded_files)
        except Exception as e:
            print(f'[경고] 상태 스냅샷 실패: {e}')
            return
    try:
        with _state_filelock:
            _atomic_write_json(STATE_FILE, snapshot)
    except Exception as e:
        print(f'[경고] 상태 저장 실패: {e}')


# 백그라운드 상태 저장 — 30MB JSON 쓰기(~2.5s)가 업로드 응답을 막지 않도록 비동기 처리.
# 다수의 dirty 신호는 한 번의 write로 합쳐진다 (coalescing).
_state_dirty = threading.Event()
_state_writer_started = False
_state_writer_lock = threading.Lock()


def _state_writer_loop():
    while True:
        _state_dirty.wait()
        # 짧은 coalesce 윈도우: 연속 업로드 요청들의 dirty 신호를 한 번에 처리
        time.sleep(0.4)
        _state_dirty.clear()
        _save_state_sync()


def _ensure_state_writer():
    global _state_writer_started
    if _state_writer_started:
        return
    with _state_writer_lock:
        if _state_writer_started:
            return
        t = threading.Thread(target=_state_writer_loop,
                             daemon=True, name='state-writer')
        t.start()
        _state_writer_started = True


def _save_state():
    """비차단 — dirty 신호만 세팅하고 즉시 반환. 백그라운드 쓰레드가 디스크에 flush."""
    _ensure_state_writer()
    _state_dirty.set()


# 인터프리터 종료 시 마지막 flush 보장
import atexit as _atexit
@_atexit.register
def _flush_state_on_exit():
    if _state_dirty.is_set():
        try:
            _save_state_sync()
        except Exception:
            pass


def _load_state():
    """디스크에서 업로드 목록을 복원. 실제 파일이 없어진 항목은 제거.
    'year' 필드가 없는 기존 항목은 기본 연도로 마이그레이션.
    """
    global uploaded_files
    if not STATE_FILE.exists():
        return
    try:
        with _state_filelock:
            with open(STATE_FILE, 'r', encoding='utf-8') as fp:
                data = json.load(fp)
        # 1차 필터: 디스크에 실제 파일이 존재하는 entry만
        on_disk = [e for e in data if Path(e.get('path', '')).exists()]
        dropped_missing_file = len(data) - len(on_disk)

        # 2차 필터: year 필드 검증 + 마이그레이션
        # — 등록된 결산기간(_valid_year)만 통과시킨다. 비어 있으면 default로 채우고,
        #   default 자체도 _valid_year 통과해야만 사용.
        # — 등록되지 않은 year(예: 옛 시기 default였다가 지금은 삭제된 분기, 오타 등)는
        #   격리해서 uploaded_files에 적재하지 않고 경고 로그만 남긴다.
        raw_default = YEARS_DATA.get('default') or ''
        default_year = raw_default if _valid_year(raw_default) else ''

        valid = []
        quarantined = []
        migrated = False
        for e in on_disk:
            yr = e.get('year') or ''
            if not yr:
                # year 비어 있으면 default로 보정 (단, default가 유효할 때만)
                if default_year:
                    e['year'] = default_year
                    migrated = True
                else:
                    quarantined.append(e)
                    continue
            elif not _valid_year(yr):
                # 등록되지 않은 year — 격리
                quarantined.append(e)
                continue

            # uploaded_at 보완
            if not e.get('uploaded_at'):
                try:
                    e['uploaded_at'] = datetime.fromtimestamp(
                        Path(e.get('path', '')).stat().st_mtime
                    ).strftime('%Y-%m-%d %H:%M:%S')
                except Exception:
                    e['uploaded_at'] = ''
                migrated = True

            valid.append(e)

        uploaded_files = valid
        print(f'[시작] 저장된 파일 {len(uploaded_files)}개 복원 완료')
        if dropped_missing_file:
            print(f'[시작] 디스크에 파일 없음으로 제외된 entry: {dropped_missing_file}개')
        if quarantined:
            print(f'[경고] 등록된 결산기간에 없는 year의 entry {len(quarantined)}개 격리됨 '
                  f'(uploaded_files에서 제외, 파일은 디스크에 그대로 유지):')
            for e in quarantined[:20]:
                print(f'  - year={e.get("year")!r} company={e.get("company")!r} '
                      f'file={e.get("original_name")!r} id={e.get("id")!r}')
            if len(quarantined) > 20:
                print(f'  ... (그 외 {len(quarantined)-20}건)')
        # 변경된 게 있으면 백그라운드 저장 트리거
        if dropped_missing_file or quarantined or migrated:
            _save_state()
    except Exception as e:
        print(f'[경고] 상태 복원 실패: {e}')
        uploaded_files = []


def allowed_file(filename):
    return Path(filename).suffix.lower() in ALLOWED_EXT


def safe_storage_name(original_name: str) -> str:
    """한글 등 유니코드 파일명도 안전하게 저장하기 위한 정리 (경로 분리자·제어문자 제거)."""
    name = Path(original_name).name
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', '_', name)
    if len(name) > 120:
        stem, dot, ext = name.rpartition('.')
        name = (stem[:100] or 'file') + (dot + ext if dot else '')
    return name or 'file.xlsm'


# ─── 라우트 ──────────────────────────────────────────────────────────────────

def _sidebar_perms(uname):
    """사이드바·버튼 가시성 제어용 권한 플래그 묶음."""
    return {
        'users_manage':     _has_permission(uname, 'users.manage'),
        'years_manage':     _has_permission(uname, 'years.manage'),
        'wce_manage':       _has_permission(uname, 'wce.manage'),
        'fx_manage':        _has_permission(uname, 'fx.manage'),
        'consol_compute':   _has_permission(uname, 'consol.compute'),
        'consol_journal':   _has_permission(uname, 'consol.journal'),
        'affiliate_perf':   _has_permission(uname, 'affiliate.performance'),
        'report_fs':        _has_permission(uname, 'report.fs'),
        'report_edit':      _has_permission(uname, 'report.edit'),
        'inter_review':     _has_permission(uname, 'inter.review'),
        'audit_export':     _has_permission(uname, 'audit.export'),
        'mgmt_export':      _has_permission(uname, 'mgmt.export'),
        'files_upload':     _has_permission(uname, 'files.upload'),
        'files_force_upload': _has_permission(uname, 'files.force_upload'),
        'files_delete':     _has_permission(uname, 'files.delete'),
        'files_reanalyze':  _has_permission(uname, 'files.reanalyze'),
        'aggregate_run':    _has_permission(uname, 'aggregate.run'),
        'package_verify':   _has_permission(uname, 'package.verify'),
        'package_query':    _has_permission(uname, 'package.query'),
        'note_aggregate':   _has_permission(uname, 'note.aggregate'),
        'dsd_export':       _has_permission(uname, 'dsd.export'),
        'cash_compute':     _has_permission(uname, 'cash.compute'),
        'cash_mapping':     _has_permission(uname, 'cash.mapping'),
        'distribute_run':   _has_permission(uname, 'distribute.run'),
        'distribute_admin': _has_permission(uname, 'distribute.admin'),
        'coa_audit':        _has_permission(uname, 'coa.audit'),
    }


def _closing_status_data(period):
    """마감현황 대시보드용 집계 — 순수 조회(읽기)만 수행, 상태를 바꾸지 않음.
    1) 환율 입력 여부  2) 패키지 제출/미제출  3) 연결조정분개 업로드 현황(연결그룹별)
    """
    # 2) 환율 입력 여부 — 해당 결산기간의 '당기' 환율이 하나라도 있으면 입력됨
    fx_all = _load_fx_rates()
    fx_entered = bool((fx_all.get(period) or {}).get('current'))

    # 3) 패키지 제출 현황 — 회사 마스터(active) 대비 업로드 여부
    #    '적용 시작 분기(since)'가 있으면 그 분기부터만 제출대상에 포함 (문자열 비교: YYYY-NQ 고정폭)
    master = _load_company_master().get('companies') or []
    active = []
    for c in master:
        if not c.get('active', True):
            continue
        since = (c.get('since') or '').strip()
        if since and period and period < since:
            continue   # 아직 적용 시작 전 → 제출대상 제외
        active.append(c)
    submitted_norms = {
        _norm_company_name(f.get('company'))
        for f in uploaded_files if f.get('year') == period
    }
    company_rows, missing = [], []
    for c in active:
        nm = (c.get('name') or '').strip()
        if not nm:
            continue
        ok = _norm_company_name(nm) in submitted_norms
        company_rows.append({'name': nm, 'submitted': ok})
        if not ok:
            missing.append(nm)
    company_rows.sort(key=lambda r: (r['submitted'], r['name']))   # 미제출 먼저
    submitted_count = sum(1 for r in company_rows if r['submitted'])

    # 4) 연결조정분개 업로드 현황 — 연결그룹별.
    #    업로드 원본파일(JOURNAL_DIR)은 파싱 후 남지 않을 수 있으므로,
    #    실제 분개 데이터(consol_journals.json)에 분개가 들어있는지로 판정한다.
    journal_rows = []
    for g in consol_list_groups():
        rec = consol_get_journal(g['id'], period) or {}
        has = bool(rec.get('adjustment_entries') or rec.get('intercompany_entries'))
        journal_rows.append({
            'name': g.get('name') or g.get('id'),
            'uploaded': has,
        })
    journal_rows.sort(key=lambda r: (r['uploaded'], r['name']))
    journal_done = sum(1 for r in journal_rows if r['uploaded'])

    return {
        'fx_entered':      fx_entered,
        'company_rows':    company_rows,
        'missing_companies': missing,
        'missing_count':   len(missing),
        'submitted_count': submitted_count,
        'total_companies': len(company_rows),
        'journal_rows':    journal_rows,
        'journal_done':    journal_done,
        'journal_total':   len(journal_rows),
    }


@app.route('/')
@login_required
def index():
    """메인페이지 — 마감현황 대시보드."""
    uname = session.get('username')
    period = YEARS_DATA.get('default') or (YEARS_DATA['years'][0] if YEARS_DATA.get('years') else None)
    data = _closing_status_data(period) if period else {
        'fx_entered': False, 'company_rows': [], 'missing_companies': [], 'missing_count': 0,
        'submitted_count': 0, 'total_companies': 0, 'journal_rows': [], 'journal_done': 0, 'journal_total': 0,
    }
    return render_template('closing_status.html',
                           username=uname,
                           is_admin=_is_admin(uname),
                           perms=_sidebar_perms(uname),
                           years=YEARS_DATA.get('years', []),
                           current_period=period,
                           locked_years=YEARS_DATA.get('locked', []),
                           **data)


@app.route('/closing-status/current-period', methods=['POST'])
@require_permission('years.manage')
def set_current_period():
    """현재 결산기간(기본 결산기간) 변경 — 관리자(years.manage) 전용."""
    body = request.get_json(silent=True) or {}
    period = (body.get('period') or request.form.get('period') or '').strip()
    if period not in YEARS_DATA.get('years', []):
        return jsonify({'error': '존재하지 않는 결산기간입니다.'}), 400
    YEARS_DATA['default'] = period
    _save_years()
    return jsonify({'ok': True, 'default': period})


# ─── 감사인 제출자료 추출 (홈) ────────────────────────────────────────────
AUDIT_PACK_DIR = RESULTS_DIR / 'audit_pack'


def _audit_pack_parts(period, uname):
    """감사인 제출자료에 들어갈 워크북 목록 — 연결정산표·현금정산표(그룹별) + 주석합산.
    그룹별 계산이 실패해도 멈추지 않고 목록에 실패 사유를 남긴다."""
    import io as _io
    import tempfile
    from openpyxl import load_workbook

    groups = [g for g in consol_list_groups() if _can_access_group(uname, g['id'])]
    consol_parts, cash_parts = [], []
    for g in groups:
        name = g.get('name') or g['id']
        try:
            ctx = _compute_group_internal(g['id'], period)
        except Exception as e:
            reason = str(e) or e.__class__.__name__
            consol_parts.append({'category': '연결정산표', 'label': f'연결정산_{name}', 'title': name,
                                 'wb': None, 'error': reason})
            cash_parts.append({'category': '현금정산표', 'label': f'현금정산_{name}', 'title': name,
                               'wb': None, 'error': reason})
            continue

        # 연결정산표 — 연결정산 화면의 엑셀과 동일 (전년 4Q 최종 비교 포함)
        try:
            result = ctx['result']
            _attach_prior_final(result, g['id'], period)
            with tempfile.TemporaryDirectory() as td:
                p = Path(td) / 'consol.xlsx'
                consol_write_excel(result, name, period, str(p))
                wb = load_workbook(str(p))
            consol_parts.append({'category': '연결정산표', 'label': f'연결정산_{name}', 'title': name,
                                 'desc': f'{name} 연결정산표 (합산·연결조정·내부거래·최종)',
                                 'wb': wb, 'sheets': ['연결정산']})
        except Exception as e:
            consol_parts.append({'category': '연결정산표', 'label': f'연결정산_{name}', 'title': name,
                                 'wb': None, 'error': str(e) or e.__class__.__name__})

        # 현금정산표 — 현금정산표 화면의 엑셀 다운로드와 동일 (0 행 숨김)
        try:
            cash = _make_cash_result(ctx, period)
            _inject_consol_compare(cash, ctx)
            bio = cf_write_excel(cash, name, period, None, hide_zero=True)
            wb = load_workbook(_io.BytesIO(bio.getvalue()))
            cash_parts.append({'category': '현금정산표', 'label': f'현금정산_{name}', 'title': name,
                               'desc': f'{name} 현금정산표 (값이 0인 행 제외)',
                               'wb': wb, 'sheets': ['현금정산표']})
        except Exception as e:
            cash_parts.append({'category': '현금정산표', 'label': f'현금정산_{name}', 'title': name,
                               'wb': None, 'error': str(e) or e.__class__.__name__})

    # 주석합산 — 주석합산 화면의 '전체 다운로드'와 동일 (표지 시트 제외)
    note_parts = []
    try:
        all_aggs = _note_aggregate_collect(period)
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / 'notes.xlsx'
            build_all_in_one_excel(period, all_aggs, p)
            wb = load_workbook(str(p))
        sheets = [s for s in wb.sheetnames if s != '전체 표지']
        if sheets:
            note_parts.append({'category': '주석합산', 'label': '주석합산',
                               'wb': wb, 'sheets': sheets})
        else:
            note_parts.append({'category': '주석합산', 'label': '주석합산', 'wb': None,
                               'error': '합산된 주석 자료가 없습니다.'})
    except Exception as e:
        note_parts.append({'category': '주석합산', 'label': '주석합산', 'wb': None,
                           'error': str(e) or e.__class__.__name__})

    return consol_parts + cash_parts + note_parts


@app.route('/audit-pack/build', methods=['POST'])
@require_permission('audit.export')
def audit_pack_build():
    """감사인 제출자료 엑셀 생성 → 다운로드 URL 반환."""
    import time as _time
    body = request.get_json(silent=True) or {}
    period = (body.get('period') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    uname = session.get('username')
    t0 = _time.time()
    try:
        parts = _audit_pack_parts(period, uname)
        AUDIT_PACK_DIR.mkdir(parents=True, exist_ok=True)
        filename = f'감사인제출자료_{period}_{_time.strftime("%Y%m%d_%H%M%S")}.xlsx'
        ok, failed = build_audit_pack(period, parts, AUDIT_PACK_DIR / filename,
                                      provisional=not _is_locked(period))
    except Exception as e:
        return _json_error(e)
    print(f'[감사인 제출자료] {period} {uname}: 시트 {len(ok)}개, 실패 {len(failed)}건, '
          f'{_time.time() - t0:.1f}초', flush=True)
    return jsonify({
        'ok': True,
        'download_url': url_for('audit_pack_download', filename=filename),
        'filename': filename,
        'sheet_count': len(ok),
        'failed': [{'category': f[0], 'label': f[1], 'reason': f[4]} for f in failed],
        'elapsed_seconds': round(_time.time() - t0, 1),
    })


@app.route('/audit-pack/download/<path:filename>')
@require_permission('audit.export')
def audit_pack_download(filename):
    if '/' in filename or '\\' in filename or '..' in filename:
        return '잘못된 파일명입니다.', 400
    path = AUDIT_PACK_DIR / filename
    if not path.exists():
        return '파일을 찾을 수 없습니다.', 404
    return send_file(str(path.resolve()), as_attachment=True, download_name=filename)


# ─── DART 감사보고서(DSD) 작성 ─────────────────────────────────────────────
# 이전 DSD 를 틀로 삼아, 주석합산 결과를 dsd_mapping.json 규칙대로 주석 표 칸에 채운다.
DSD_DIR = RESULTS_DIR / 'dsd'
_DSD_TOKEN_RE = re.compile(r'^[0-9a-f]{16}$')


def _dsd_work_paths(token):
    return (DSD_DIR / f'{token}_template.dsd', DSD_DIR / f'{token}_notes.xlsx',
            DSD_DIR / f'{token}_fs.json')


@app.route('/dsd-report')
@require_permission('dsd.export')
def dsd_report_page():
    years_list = YEARS_DATA.get('years', [])
    q4 = [y for y in years_list if y.endswith('-4Q')]
    year = (request.args.get('year') or '').strip()
    if not year or not _valid_year(year):
        year = q4[0] if q4 else (years_list[0] if years_list else '')
    uname = session.get('username')
    groups = [{'id': g.get('id'), 'name': g.get('name')} for g in consol_list_groups()
              if g.get('id') and _can_access_group(uname, g.get('id'))]
    default_gid = next((g['id'] for g in groups if (g['name'] or '').strip() == MGMT_GROUP_NAME),
                       groups[0]['id'] if groups else '')
    return render_template('dsd_report.html', year=year, years=q4 or years_list,
                           groups=groups, default_gid=default_gid, username=uname)


def _dsd_sub_values(ctx):
    """주석 '주요 종속기업의 요약재무현황' 용 — 연결정산표 회사 열별 자산·부채·매출·당기순이익 (원).
    연결 종속기업(상역(연결) 등)은 그 회사 열 = 하위 연결 값이다."""
    import dsd_fs
    codes = set(((dsd_fs.load_fs_mapping().get('subsidiaries') or {}).get('cols') or {}).values())
    out = {}
    for r in (ctx.get('result') or {}).get('rows') or []:
        c = str(r.get('code') or '')
        if c in codes:
            for nm, v in (r.get('companies') or {}).items():
                out.setdefault(nm, {})[c] = float(v or 0)
    return out


def _dsd_prepare(doc, period, notes_path, fs_rows, do_roll):
    """틀 DSD 에 이월·기수변경을 적용하고 칸별 결과(주석 + 재무제표)를 만든다.
    미리보기와 생성이 같은 순서로 불러 결과 순번이 같아야 한다."""
    import dsd_builder, dsd_rollover, dsd_periods, dsd_fs
    from dsd_engine import DSDDocument
    tyear = dsd_periods.template_year(doc)
    shift = (int(period[:4]) - tyear) if (do_roll and tyear) else 0
    period_info = {'template_year': tyear, 'shift': shift, 'requested': bool(do_roll)}
    roll = None
    if shift > 0:
        roll = dsd_rollover.rollover(doc, shift)
        period_info.update(dsd_periods.bump(doc, shift))
    mapping = dsd_builder.load_mapping()
    # 피투자회사가 그룹 회사인 지분(연결조정으로 제거)을 빼는 필터용
    mapping['_group_companies'] = [c.get('name') for c in (_load_company_master().get('companies') or [])]
    # 틀이 작년(이전 연도) DSD 면 문장 속 전기 숫자({P}) = 틀의 당기 숫자 — 이월 체크와 무관
    mapping['_carry'] = bool(tyear) and tyear < int(period[:4])
    mapping['_fs'] = fs_rows                             # 문장 속 숫자 중 재무제표에서 오는 것
    results = dsd_builder.plan(doc, dsd_builder.NoteSheets(notes_path), mapping)
    if fs_rows:
        results += dsd_fs.plan_fs(doc, dict(fs_rows, _carry=mapping['_carry']))
    period_info['n_main'] = len(results)
    # 이월로 행 구조가 바뀔 수 있어, 편집을 반영해 다시 읽은 문서에서 칸을 찾는다
    results += _dsd_blank_plan(DSDDocument.derived(doc), fs_rows, roll)
    return roll, period_info, results


def _dsd_blank_plan(doc, fs_rows, roll):
    """빈칸으로 둘 칸 — 회사가 DART 편집기에서 직접 쓴다. 미리보기·생성이 같은 순서로 부른다.
      · 자본변동표 당기 블록 (재무제표 채우기 또는 이월 때)
      · dsd_mapping.json 의 blank 표 열 (예: 사용이 제한된 금융상품 당기말)
      · dsd_mapping.json 의 carry_opening — (당기) 표 기초 = (전기) 표 기말, 나머지 빈칸 (예: 지분법평가내역)
      · dsd_mapping.json 의 pct_format 표 열 — % 표기 자리수 (예: 매도가능증권 지분율 3% → 3.00%)"""
    import dsd_sce, dsd_builder
    out = []
    if fs_rows or roll is not None:
        out += dsd_sce.plan_sce_blank(doc)
    mp = dsd_builder.load_mapping()
    out += dsd_sce.plan_blank_cols(doc, mp.get('blank') or [])
    out += dsd_sce.plan_carry_opening(doc, mp.get('carry_opening') or [])
    out += dsd_sce.plan_pct_format(doc, mp.get('pct_format') or [])
    return out


@app.route('/dsd-report/preview', methods=['POST'])
@require_permission('dsd.export')
def dsd_report_preview():
    """업로드한 DSD + 해당 기간 주석합산·보고용 재무제표 → 칸별 기존값/새값 미리보기."""
    import time as _time
    import zipfile as _zip
    from dsd_engine import DSDDocument
    import dsd_builder, dsd_rollover
    period = (request.form.get('period') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    f = request.files.get('dsd')
    if not f or not (f.filename or '').lower().endswith('.dsd'):
        return jsonify({'error': '틀로 쓸 DSD 파일(.dsd)을 올려주세요.'}), 400
    uname = session.get('username')
    want_fs = request.form.get('fs') == '1'
    gid = (request.form.get('group_id') or '').strip()
    if want_fs and (not gid or not _can_access_group(uname, gid)):
        return jsonify({'error': '재무제표를 만들 연결그룹을 선택해주세요.'}), 400
    t0 = _time.time()
    DSD_DIR.mkdir(parents=True, exist_ok=True)
    token = secrets.token_hex(8)
    tpl_path, notes_path, fs_path = _dsd_work_paths(token)
    f.save(str(tpl_path))
    converted = False
    try:
        with _zip.ZipFile(str(tpl_path)) as z:
            if 'contents.xml' not in z.namelist():
                raise ValueError('contents.xml 없음')
        # 감사인의 연결감사보고서를 틀로 올리면 감사전 연결재무제표 형식으로 바꿔서 쓴다 (작업 사본만)
        import dsd_convert
        converted = dsd_convert.convert_file_if_audit(str(tpl_path))
        doc = DSDDocument(str(tpl_path))
    except Exception as e:
        tpl_path.unlink(missing_ok=True)
        return jsonify({'error': f'DSD 파일을 읽지 못했습니다: {e}'}), 400
    fs_note = ''
    fs_rows = None
    try:
        all_aggs = _note_aggregate_collect(period)
        build_all_in_one_excel(period, all_aggs, notes_path)
        if want_fs:
            if _unclosed_status(period) == 'blocked':
                fs_note = f'{period} 은(는) 마감 전이라 재무제표를 채우지 않았습니다. ({UNCLOSED_MSG})'
            else:
                ctx, pp, pctx, pm = _report_prepare_ctx(gid, period)
                fs_rows = {st: _compute_report_fs(gid, period, st, ctx=ctx, prior_period=pp,
                                                  prior_ctx=pctx, prior_mode=pm)['rows']
                           for st in ('BS', 'PL', 'CF')}
                fs_rows['SUBS'] = _dsd_sub_values(ctx)
                # 연결정산표 계정별 최종값 — 매핑의 'TB:계정코드'
                fs_rows['TB'] = {str(r['code']).strip(): float(r.get('final') or 0)
                                 for r in ctx['result']['rows'] if r.get('code')}
                # 주석 5.2 매도가능증권 변동 — 주석합산 A2-2 '연결조정 반영 후' (없으면 합계)
                a2r = all_aggs.get('a2_securities_roll') or {}
                fs_rows['A2ROLL'] = ((a2r.get('consol_adj') or {}).get('adjusted_krw')
                                     or a2r.get('totals_by_item_krw') or {})
                # 주석 7.1 투자부동산 변동 — 주석합산 A3-4 구분별 '연결조정 반영 후' (없으면 구분 합계)
                ipr = all_aggs.get('a3_ip_roll') or {}
                fs_rows['IPROLL'] = ({c['cat']: c.get('adjusted_krw') or {} for c in ipr.get('consol_adj_cats') or []}
                                     or {cat: next((c for c in ipr.get('cat_totals') or [] if c.get('label') == lbl), {})
                                         for cat, lbl in A3_IP_ROLL_CATS})
                # 주석 8.4 감가상각비 · 9.2 무형자산상각액 계정과목별 — 합계 = 보고 그룹 현금정산표 최종값,
                #   판관비 = 손익계산서 상각비, 제조원가 = 합계 − 판관비 (dsd_fs.plan_dep_by_account)
                dep_codes = {'DEP84': DEP84_CASH_CODES, 'AMORT92': AMORT92_CASH_CODES}
                try:
                    bc = _cash_code_finals(ctx, period, sum(dep_codes.values(), ()))
                    for k, codes in dep_codes.items():
                        fs_rows[k] = {'total': sum(bc[x] for x in codes), 'by_code': {x: bc[x] for x in codes}}
                    # 손익계산서 '감가상각비' 줄에는 투자부동산상각비(4300304)가 합쳐져 있어 8.4 판관비에서 뺀다
                    fs_rows['DEP84']['sga_less'] = _dep84_sga_less(ctx)
                except Exception as e:  # noqa: BLE001
                    for k in dep_codes:
                        fs_rows[k] = {'error': f'현금정산표 상각비 계산 실패: {e}'}
                # 주석 11.3 퇴직급여 — IFRS 적용회사 금액 (합계·판관비에서 뺀다)
                try:
                    fs_rows['RET113'] = _ret113_ifrs(ctx, period)
                except Exception as e:  # noqa: BLE001
                    fs_rows['RET113'] = {'error': f'IFRS 적용회사 퇴직급여 계산 실패: {e}'}
                # 주석 20.1 사용권자산의 증가 · 유형자산 등 취득으로 인한 미지급금 증가 — 주석합산 항목의 KRW 합계값
                #   (매핑 'AGG:항목키:krw_…')
                fs_rows['AGG'] = {ak: {k: v for k, v in (all_aggs.get(ak) or {}).items()
                                       if k.startswith('krw_') and isinstance(v, (int, float))}
                                  for ak in ('a5_rou_changes', 'l5_ppe_payables') if all_aggs.get(ak)}
                # 주석 23.1.1 사용권자산 변동 (당기) — 자산종류별 연결조정 반영 후 (매핑 'AGG:a5_rou_changes:krw_after_부동산키_항목')
                if 'a5_rou_changes' in fs_rows['AGG']:
                    fs_rows['AGG']['a5_rou_changes'].update(_a5_rou_after_flat(all_aggs['a5_rou_changes']))
                # 주석 23.2.3 리스의 총 현금유출액 — 주석합산 A5 2. 리스 손익 항목별 KRW 합계 (매핑 'AGG:a5_lease_pl:krw_interest' 등)
                lpl = (all_aggs.get('a5_lease_pl') or {}).get('totals_by_item_krw')
                if isinstance(lpl, dict):
                    fs_rows['AGG']['a5_lease_pl'] = {f'krw_{k}': float(v or 0) for k, v in lpl.items()}
                # 주석 24.2 충당부채 변동 — 주석합산 L6 1. 구분별 연결조정·수기조정 반영 후
                #   (매핑 'AGG:l6_provisions:krw_after_구분_항목'). 연결조정을 못 구했으면 넣지 않음 (매핑이 오류로 표시)
                l6 = all_aggs.get('l6_provisions') or {}
                if l6.get('has_consol'):
                    by = {c.get('cat'): c for c in l6.get('cat_totals') or []}
                    fs_rows['AGG']['l6_provisions'] = {
                        f'krw_after_{cat}_{k}': float((by.get(cat) or {}).get(f'after_krw_{k}') or 0)
                        for cat, _l in L6_PROV_CATS for k in L6_PROV_KEYS}
                # 주석 20.1 사채의 유동성대체 등 — 주석합산 L5 1-1 비현금거래 계정별 차변/대변 KRW (매핑 'L5CR:코드')
                l5 = all_aggs.get('l5_noncash') or {}
                fs_rows['L5'] = ({'cr': {a['code']: a['krw_cr'] for a in l5.get('accounts') or []},
                                  'dr': {a['code']: a['krw_dr'] for a in l5.get('accounts') or []}}
                                 if 'accounts' in l5 else {'error': '주석합산 L5 비현금거래 합산 실패'})
                # 주석 20.1 장기차입금의 유동성대체 — 패키지 CF3 제3자, 단기대여금의 장기대여금 대체 — 패키지 CF1 제3자
                for sk, keys in (('CF3', CF3_NOTE_KEYS), ('CF1', CF1_NOTE_KEYS)):
                    try:
                        fs_rows[sk] = _cf3_third(ctx, f'{sk}_제3자', keys)
                    except Exception as e:  # noqa: BLE001
                        fs_rows[sk] = {'error': f'패키지 {sk} 합산 실패: {e}'}
                # 주석 16 매출원가 — 당기제품제조원가
                try:
                    fs_rows['COGS16'] = _cogs16_mfg(ctx)
                except Exception as e:  # noqa: BLE001
                    fs_rows['COGS16'] = {'error': f'당기총제조비용 계산 실패: {e}'}
                # 주석 10.3 지급보증충당부채 — 글로벌세아 개별 + 연결조정
                try:
                    fs_rows['GUAR103'] = _guar103(ctx)
                except Exception as e:  # noqa: BLE001
                    fs_rows['GUAR103'] = {'error': f'지급보증충당부채 계산 실패: {e}'}
                # 주석 18 법인세비용 — 이연법인세·법인세비용 연결조정
                try:
                    fs_rows['TAX18'] = _tax18_adj(ctx)
                except Exception as e:  # noqa: BLE001
                    fs_rows['TAX18'] = {'error': f'법인세 연결조정 계산 실패: {e}'}
                # 주석 8.1 유형자산 변동 — 주석합산 F1 순액 변동표 '수기조정 후'
                # 주석 9.1 무형자산 변동 — 주석합산 F2 순액 변동표 '수기조정 후'
                # 주석 20.1 건설중인자산의 본계정대체 — 주석합산 F1 섹션별 계정 행 '연결조정 반영 후' (매핑 'F1:섹션:코드:항목')
                f1 = all_aggs.get('f1_ppe') or {}
                fs_rows['F1'] = ({s['key']: {r['code']: r for r in (s.get('after_rows') or s.get('rows') or [])}
                                  for s in f1['sections']}
                                 if f1.get('sections') else {'error': '주석합산 F1 유형자산 변동 합산 실패'})
                for fk, ak in (('PPEROLL', 'f1_ppe'), ('INTROLL', 'f2_intangible')):
                    fs_rows[fk] = {r['key']: r.get('values') or {}
                                   for r in ((all_aggs.get(ak) or {}).get('net_table') or {}).get('rows') or []}
                # 주석 10.1 차입금 — 연결정산표 + 주석합산 L1·L2 + 연결조정분개(신종자본증권)
                try:
                    import dsd_borrow, dsd_fs
                    from consol_schema import get_journal as _gj
                    fs_rows['BORROW'] = dsd_borrow.collect(
                        ctx['result']['rows'], all_aggs.get('l1'), all_aggs.get('l2_long_term_borrowings'),
                        all_aggs.get('l2_debentures'), _gj(gid, period), dsd_fs.load_fs_mapping()['borrowings'])
                except Exception as e:  # noqa: BLE001
                    traceback.print_exc()
                    fs_rows['BORROW'] = {'error': f'차입금 자료 계산 실패: {e}'}
                # 부채성 금융상품 만기분석 — 주석합산 L2 만기분석 합계표의 제3자
                mat = all_aggs.get('l2_maturity') or {}
                fs_rows['MATURITY'] = {
                    'rows': [r for r in mat.get('account_totals') or [] if r['group'] == '제3자' and not r['sub']],
                    'errors': [x.lstrip('※ ') for x in mat.get('account_notes') or [] if x.startswith('※')]}
                # 주석 9.3 영업권 — 주석합산 F2 영업권 명세 '수기조정 후'
                gw = all_aggs.get('f2_goodwill') or {}
                fs_rows['GOODWILL'] = {
                    'rows': [{'name': r['name'], 'amount': r['amount']} for r in gw.get('rows') or []],
                    'errors': (gw.get('errors') or []) + ([] if abs(gw.get('diff') or 0) < 1 else [
                        f"명세 합계가 연결정산표 영업권과 {gw['diff']:,.0f}원 다릅니다."])}
                fs_path.write_text(json.dumps(fs_rows, ensure_ascii=False, default=str),
                                   encoding='utf-8')
        roll, pinfo, results = _dsd_prepare(doc, period, notes_path, fs_rows,
                                            request.form.get('rollover') == '1')
    except Exception as e:
        traceback.print_exc()
        return _json_error(e)
    print(f'[DSD 미리보기] {period} {uname}: {len(results)}칸, '
          f'{_time.time() - t0:.1f}초', flush=True)
    roll_info = None
    if roll is not None:
        unref = dsd_rollover.unrefreshed(roll, results)
        roll_info = {
            'tables': [{k: x[k] for k in ('table', 'mode', 'cells', 'anchor', 'caption')}
                       for x in roll['tables']],
            'manual': roll['manual'],
            'unrefreshed': len(unref),
            'unrefreshed_tables': len({u['table'] for u in unref}),
        }
    return jsonify({
        'token': token,
        'period': period,
        'template_name': f.filename,
        'rollover': roll_info,
        'period_info': pinfo,
        'fs_note': fs_note,
        'converted': converted,
        'results': dsd_builder.public(results),
        'elapsed_seconds': round(_time.time() - t0, 1),
    })


@app.route('/dsd-report/build', methods=['POST'])
@require_permission('dsd.export')
def dsd_report_build():
    """미리보기에서 고른 칸만 적용해 새 DSD 와 변경내역 엑셀을 만든다."""
    import time as _time
    from openpyxl import Workbook
    from dsd_engine import DSDDocument
    import dsd_builder, dsd_rollover
    body = request.get_json(silent=True) or {}
    token = str(body.get('token') or '')
    period = (body.get('period') or '').strip()
    if not _DSD_TOKEN_RE.match(token) or not _valid_year(period):
        return jsonify({'error': '미리보기를 먼저 실행해주세요.'}), 400
    tpl_path, notes_path, fs_path = _dsd_work_paths(token)
    if not tpl_path.exists() or not notes_path.exists():
        return jsonify({'error': '미리보기 자료가 없습니다. 미리보기를 다시 실행해주세요.'}), 400
    selected = {int(i) for i in (body.get('selected') or []) if str(i).isdigit()}
    try:
        fs_rows = json.loads(fs_path.read_text(encoding='utf-8')) if fs_path.exists() else None
        doc = DSDDocument(str(tpl_path))
        roll, pinfo, results = _dsd_prepare(doc, period, notes_path, fs_rows,
                                            bool(body.get('rollover')))
        n_main = pinfo['n_main']
        applied = dsd_builder.apply(doc, results[:n_main], {i for i in selected if i < n_main})
        if len(results) > n_main:
            # 빈칸(자본변동표 당기·blank 표): 앞의 편집을 반영해 다시 읽은 문서에 적용한다 (미리보기와 같은 순번)
            doc = DSDDocument.derived(doc)
            post = _dsd_blank_plan(doc, fs_rows, roll)
            results = results[:n_main] + post
            applied += dsd_builder.apply(doc, post, {i - n_main for i in selected if i >= n_main})
        # 빈 열 삭제 — blank 규칙 drop=true 열이 모두 비었으면 표에서 지운다 (예: 23.1.1 당기 사업결합으로 인한 증가)
        dropped = []
        blank_conf = dsd_builder.load_mapping().get('blank') or []
        if any(b.get('drop') for b in blank_conf):
            import dsd_sce
            doc, dropped = dsd_sce.drop_empty_cols(DSDDocument.derived(doc), blank_conf)
        stamp = _time.strftime('%Y%m%d_%H%M%S')
        dsd_name = f'감사보고서_{period}_{stamp}.dsd'
        log_name = f'감사보고서_{period}_{stamp}_변경내역.xlsx'
        doc.save(str(DSD_DIR / dsd_name))
        wb = Workbook()
        ws = wb.active
        ws.title = '변경내역'
        ws.append(['적용', '주석', '표', '행', '열', '기존값', '새값', '합산값(원)', '상태',
                   '확인필요', '시트', '계산식', '메모'])
        for i, it in enumerate(results):
            ws.append(['Y' if (i in selected and it['status'] != 'error') else '',
                       it['table_id'], it['table_name'], it['row'], it['col'], it['old'],
                       it['new'], it['raw'], it['status'], 'Y' if it.get('review') else '',
                       it.get('sheet', ''), it.get('expr', ''), it['message']])
        for x in dropped:
            ws.append(['Y', x['table_id'], x['table_name'], '(열 전체)', x['col'], '', '', None, 'changed',
                       '', '', '빈 열 삭제', f"DSD 표 {x['dsd_table']} — 값이 없는 열을 지움"])
        for col, w in zip('ABCDEFGHIJKLM', (6, 10, 24, 34, 22, 16, 16, 18, 9, 9, 26, 40, 30)):
            ws.column_dimensions[col].width = w
        if roll is not None:
            ws2 = wb.create_sheet('당기→전기 이월')
            kisu = pinfo.get('kisu')
            ws2.append(['기수·날짜', f"연도 +{pinfo['shift']}"
                        + (f" · 제{kisu[0]}기 → 제{kisu[1]}기" if kisu else ''),
                        f"{pinfo.get('cells', 0)}칸 · 기간코드 {pinfo.get('attrs', 0)}곳"])
            ws2.append([])
            ws2.append(['DSD 표 번호', '방식', '복사한 칸 수', '단위/구분', '표 앞 문단'])
            for x in roll['tables']:
                ws2.append([x['table'], x['mode'], x['cells'], x['caption'], x['anchor']])
            for x in roll['manual']:
                ws2.append([x['table'], '수동 확인', '', x['reason'], x['anchor']])
            for col, w in zip('ABCDE', (12, 30, 24, 50, 70)):
                ws2.column_dimensions[col].width = w
            ws3 = wb.create_sheet('직접 고칠 당기칸')
            ws3.append(['DSD 표 번호', '단위/구분', '표 앞 문단', '행', '열', '작년 값(그대로 남음)'])
            for u in dsd_rollover.unrefreshed(roll, results, selected):
                ws3.append([u['table'], u['caption'], u['anchor'], u['row'], u['col'], u['text']])
            for col, w in zip('ABCDEF', (12, 20, 60, 34, 26, 20)):
                ws3.column_dimensions[col].width = w
        wb.save(str(DSD_DIR / log_name))
    except Exception as e:
        traceback.print_exc()
        return _json_error(e)
    print(f'[DSD 생성] {period} {session.get("username")}: {applied}칸 적용', flush=True)
    return jsonify({
        'ok': True,
        'applied': applied,
        'dropped_cols': [f"{x['table_id']} {x['col']}" for x in dropped],
        'download_url': url_for('dsd_report_download', filename=dsd_name),
        'log_url': url_for('dsd_report_download', filename=log_name),
        'filename': dsd_name,
    })


@app.route('/dsd-report/download/<path:filename>')
@require_permission('dsd.export')
def dsd_report_download(filename):
    if '/' in filename or '\\' in filename or '..' in filename \
            or filename.endswith(('_template.dsd', '_notes.xlsx')):
        return '잘못된 파일명입니다.', 400
    path = DSD_DIR / filename
    if not path.exists() or path.suffix.lower() not in ('.dsd', '.xlsx'):
        return '파일을 찾을 수 없습니다.', 404
    return send_file(str(path.resolve()), as_attachment=True, download_name=filename)


# ─── 경영진 보고자료 추출 (홈) ────────────────────────────────────────────
MGMT_GROUP_NAME = '글로벌세아'       # 보고 대상 연결그룹 (시계열 분석과 같음)


def _mgmt_metrics(raw, factor):
    """연결 raw 수치 → 연결실적요약 지표. 손익은 factor 로 연환산, 재무상태는 그대로."""
    op = raw['op'] * factor
    interest = abs(raw['interest']) * factor
    ebitda = op + raw['amort'] * factor
    debt, cash = raw['debt_total'], raw['cash']
    liab, equity = raw['liab'], raw['equity']
    net_debt = debt - cash
    return {
        'assets': raw['assets'], 'liab': liab, 'debt': debt, 'net_debt': net_debt, 'equity': equity,
        'debt_ratio': (liab / equity * 100) if equity else None,
        'ebitda': ebitda,
        'nd_ebitda': (net_debt / ebitda) if ebitda > 0 else None,
        'op': op, 'interest': interest,
        'icr': (op / interest) if interest else None,
    }


def _mgmt_prior_manual(group_id, year):
    """시스템에 전년 4Q 연결이 없을 때 — 대시보드에 수기 입력한 전년 연결값으로 채울 수 있는 항목만."""
    rec = consol_get_prior(group_id) or {}
    bs = (rec.get('bs_by_year') or {}).get(str(year)) or {}
    pl = (rec.get('pl_by_period') or {}).get(f'{year}-4Q') or {}
    if not bs and not pl:
        return None
    liab, equity = bs.get('부채총계'), bs.get('자본총계')
    return {
        'assets': bs.get('자산총계'), 'liab': liab, 'debt': bs.get('차입금총계'), 'net_debt': None,
        'equity': equity,
        'debt_ratio': (liab / equity * 100) if liab is not None and equity else None,
        'ebitda': None, 'nd_ebitda': None, 'op': pl.get('영업이익'), 'interest': None, 'icr': None,
    }


def _mgmt_summary(period):
    """연결실적요약 — 당해(선택 기간) vs 전년(전년 4Q, 연간)."""
    m = PERIOD_RE.match(period or '')
    g = next((g for g in consol_list_groups() if (g.get('name') or '').strip() == MGMT_GROUP_NAME), None)
    if not m or not g:
        return {'error': f"'{MGMT_GROUP_NAME}' 연결그룹을 찾을 수 없습니다."}
    year, q = int(m.group(1)), int(m.group(2))
    factor = 1.0          # 연환산하지 않은 분기 누적 그대로 (경영진 보고 요청)

    def _raw(p):
        # 패키지가 없는 기간은 0 으로 채워져 오므로 자산총계가 0 이면 자료 없음으로 본다
        r = _ts_compute_period(g['id'], p) if _valid_year(p) else None
        return r if r and r.get('assets') else None

    cur_raw = _raw(period)
    prior_period = f'{year - 1}-4Q'
    prior, prior_source = None, None
    if _unclosed_status(prior_period) != 'blocked':
        prior_raw = _raw(prior_period)
        if prior_raw:
            prior, prior_source = _mgmt_metrics(prior_raw, 1.0), 'system'
    if prior is None:
        prior = _mgmt_prior_manual(g['id'], year - 1)
        prior_source = 'manual' if prior else None
    return {
        'group': g.get('name'), 'year': year, 'quarter': q, 'annualized': factor != 1.0,
        'current': _mgmt_metrics(cur_raw, factor) if cur_raw else None,
        'prior': prior, 'prior_year': year - 1, 'prior_source': prior_source,
    }


def _mgmt_fs_keep(stmt, rows):
    """보고용 재무제표에서 중분류까지만 남긴다.
    BS: 표제·소계 + 0레벨 상세(비지배지분) / PL: 0레벨 + 당기순이익 아래 지배·비지배 / CF: 소계만.
    값이 모두 0인 하위 라인은 뺀다."""
    out = []
    parent = None
    for r in rows:
        if r['level'] == 0:
            parent = r['name']
        if stmt == 'BS':
            keep = r['kind'] != 'detail' or r['level'] == 0
        elif stmt == 'PL':
            keep = r['level'] == 0 or '당기순이익' in (parent or '')
        else:
            keep = r['kind'] != 'detail'
        if not keep:
            continue
        zero = abs(r['cur']) < 5e7 and abs(r['pri']) < 5e7          # 억원 반올림 0
        if zero and r['kind'] != 'header' and (r['level'] >= 1 or r['kind'] == 'detail'):
            continue
        out.append({'name': re.sub(r'\s*\(주석\s*\d+\)', '', r['name']).strip(),
                    'level': r['level'], 'kind': r['kind'], 'cur': r['cur'], 'pri': r['pri']})
    return out


def _mgmt_fs(period):
    """연결 재무제표 (보고용 재무제표의 BS·PL·CF, 중분류까지)."""
    g = next((g for g in consol_list_groups() if (g.get('name') or '').strip() == MGMT_GROUP_NAME), None)
    if not g:
        return {'error': f"'{MGMT_GROUP_NAME}' 연결그룹을 찾을 수 없습니다."}
    ctx, prior_period, prior_ctx, prior_mode = _report_prepare_ctx(g['id'], period)
    if not (ctx.get('files') or []):
        return {'error': f'{period} 연결 자료가 없습니다.'}
    cash = _make_cash_result(ctx, period)
    out = {'prior_period': prior_period, 'prior_mode': prior_mode}
    for st in ('BS', 'PL', 'CF'):
        d = _compute_report_fs(g['id'], period, st, ctx=ctx, cash=cash, prior_period=prior_period,
                               prior_ctx=prior_ctx, prior_mode=prior_mode)
        out[st] = {'title': re.sub(r'\s+', '', d['title']), 'rows': _mgmt_fs_keep(st, d['rows']),
                   'has_prior': (d['bs_prior_ok'] if st == 'BS'
                                 else prior_mode is not None and (st != 'CF' or d['prior_cash']))}
        if st == 'BS':
            out['BS'].update(_mgmt_bs_split(d['rows'], out['BS']['rows']))
    return out


def _mgmt_bs_split(full_rows, kept_rows):
    """재무상태표를 자산 / 부채·자본 두 표로 나눈다.
    부채는 유동·비유동 각각 차입금(총차입금 정의 BORROWING_CODES)과 기타로 나눈다."""
    debt_set = set(BORROWING_CODES)
    debt = {'유동': [0.0, 0.0], '비유동': [0.0, 0.0]}
    liab = {}                                         # '유동'/'비유동'/'총계' → (이름, 당기, 전기)
    section = None
    for r in full_rows:
        nm = r['name'].strip()
        if r['level'] == 0 and r['kind'] == 'subtotal':
            if '비유동부채' in nm:
                section = '비유동'
                liab[section] = (nm, r['cur'], r['pri'])
            elif '유동부채' in nm:
                section = '유동'
                liab[section] = (nm, r['cur'], r['pri'])
            elif nm.startswith('부채총계'):
                liab['총계'] = (nm, r['cur'], r['pri'])
                section = None
            else:
                section = None
        elif section and r['kind'] == 'detail' and r['codes'] and set(r['codes']) <= debt_set:
            debt[section][0] += r['cur']
            debt[section][1] += r['pri']

    assets, equity, part = [], [], None
    for r in kept_rows:
        nm = r['name'].strip()
        if r['kind'] == 'header':
            part = {'자산': 'A', '부채': 'L', '자본': 'E'}.get(nm, part)
            if part == 'E':
                equity.append(r)
            continue
        if part == 'A':
            assets.append(r)
        elif part == 'E':
            equity.append(r)

    def _row(name, cur, pri, level, kind):
        return {'name': name, 'level': level, 'kind': kind, 'cur': cur, 'pri': pri}

    le = [{'name': '부채', 'level': 0, 'kind': 'header', 'cur': 0.0, 'pri': 0.0}]
    for key, d_name, o_name in (('유동', '유동차입금', '기타유동부채'),
                                ('비유동', '비유동차입금', '기타비유동부채')):
        if key not in liab:
            continue
        nm, cur, pri = liab[key]
        dc, dp = debt[key]
        le += [_row(nm, cur, pri, 0, 'subtotal'),
               _row(d_name, dc, dp, 1, 'detail'),
               _row(o_name, cur - dc, pri - dp, 1, 'detail')]
    if '총계' in liab:
        le.append(_row(*liab['총계'], 0, 'subtotal'))
    return {'assets': assets, 'liab_equity': le + equity}


def _mgmt_holding(period):
    """지주비율 현황 (주요 경영보고 > 지주비율 현황과 같은 계산)."""
    if period < HOLDING_START_PERIOD:
        return {'error': f'지주비율 현황은 {HOLDING_START_PERIOD}부터 제공합니다.'}
    return _compute_holding_ratio(period)


def _mgmt_affiliates(period):
    """주요 계열사별 실적 — 해당분기와 작년 4Q (주요 경영보고 > 계열사별 실적과 같은 계산)."""
    if period < SYSTEM_CLOSE_START_PERIOD:
        return {'error': f'계열사별 실적은 {SYSTEM_CLOSE_START_PERIOD}부터 제공합니다.'}
    m = PERIOD_RE.match(period or '')
    prior_period = f'{int(m.group(1)) - 1}-4Q' if m else None
    out = {'current': _compute_affiliate_performance(period),
           'prior': None, 'prior_period': prior_period}
    # 작년 4Q 는 화면의 조회 시작 분기 이전이어도 보여준다 (경영진 보고 비교용)
    if not prior_period or not _valid_year(prior_period):
        out['prior_note'] = f'{prior_period or "전년 4Q"} 결산 자료가 없어 표시하지 못했습니다.'
    elif _unclosed_status(prior_period) == 'blocked':
        out['prior_note'] = f'{prior_period} {UNCLOSED_MSG}'
    else:
        out['prior'] = _compute_affiliate_performance(prior_period)
    return out


@app.route('/mgmt-report/pdf')
@require_permission('mgmt.export')
def mgmt_report_pdf():
    """경영진 보고자료 PDF 다운로드. 마감 전 기간은 잠정치 조회 권한이 있어야 한다."""
    period = (request.args.get('period') or '').strip()
    if not _valid_year(period):
        return '유효한 결산기간을 선택해주세요.', 400
    blocked = _unclosed_file(period)
    if blocked:
        return blocked
    try:
        from mgmt_report import build_mgmt_report      # reportlab 이 없어도 앱은 뜨도록 지연 import
    except ImportError:
        return 'PDF 생성 모듈(reportlab)이 설치되어 있지 않습니다. pip install -r requirements.txt 를 실행해주세요.', 500
    try:
        def _part(fn):
            # 한 장의 계산이 실패해도 나머지 장은 만든다 — 실패한 장에는 사유를 표시
            try:
                return fn(period)
            except Exception as e:
                traceback.print_exc()
                return {'error': f'자료를 만들지 못했습니다: {e}'}
        pdf = build_mgmt_report(period, provisional=not _is_locked(period),
                                data={'summary': _part(_mgmt_summary),
                                      'affiliates': _part(_mgmt_affiliates),
                                      'fs': _part(_mgmt_fs),
                                      'holding': _part(_mgmt_holding)})
    except Exception as e:
        traceback.print_exc()
        return f'PDF 생성 중 오류: {e}', 500
    return send_file(io.BytesIO(pdf), mimetype='application/pdf', as_attachment=True,
                     download_name=f'경영진보고자료_{period}.pdf')


@app.route('/package-upload')
@login_required
def package_upload_page():
    """패키지 업로드 — 기존 메인페이지(업로드/합산/파일목록) 내용."""
    uname = session.get('username')
    return render_template('index.html', files=uploaded_files,
                           username=uname,
                           is_admin=_is_admin(uname),
                           perms=_sidebar_perms(uname),
                           years=YEARS_DATA['years'],
                           default_year=YEARS_DATA.get('default'),
                           locked_years=YEARS_DATA.get('locked', []))


@app.route('/upload', methods=['POST'])
@login_required
@require_permission('files.upload')
def upload():
    if 'files' not in request.files:
        return jsonify({'error': '파일이 없습니다.'}), 400

    year = (request.args.get('year') or request.form.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산연도를 선택해주세요.'}), 400

    if _is_locked(year) and not _is_admin(session.get('username')):
        return jsonify({
            'error': f'{year} 결산기간은 마감되어 업로드할 수 없습니다. (관리자 문의)'
        }), 403

    results = []
    files = request.files.getlist('files')

    for f in files:
        save_path = None
        try:
            if not f.filename:
                continue
            if not allowed_file(f.filename):
                results.append({'name': f.filename, 'error': '지원하지 않는 파일 형식'})
                continue

            uid = str(uuid.uuid4())[:8]
            safe_name = safe_storage_name(f.filename)
            save_path = UPLOAD_DIR / f'{uid}_{safe_name}'

            f.save(str(save_path))

            # ─── 무결성 토큰 검증 (정식 배포 파일 여부) ───
            # 기본은 모두 차단. 우회 권한(files.force_upload) 보유자가 force_upload=true 로
            # 명시적으로 켜야만 우회 (시스템관리자·연결담당자).
            can_force = _has_permission(session.get('username'), 'files.force_upload')
            force_upload = (str(request.form.get('force_upload') or
                                request.args.get('force_upload') or '').lower()
                            in ('1', 'true', 'yes', 'on'))
            allow_bypass = can_force and force_upload
            bypass_warning = None
            tok = verify_dist_token(str(save_path))
            if not tok['ok']:
                msg_map = {
                    'token_missing':   '정식 배포 파일이 아닙니다. 사이드바 "배포용 생성"에서 받은 파일을 업로드해주세요.',
                    'sig_invalid':     '파일이 변조되었거나 다른 시스템에서 생성된 산출물입니다.',
                    'payload_corrupt': '토큰 데이터가 손상되었습니다. 새로 발급받아 주세요.',
                }
                err_msg = msg_map.get(tok.get('reason'), '토큰 검증 실패')
                if not allow_bypass:
                    save_path.unlink(missing_ok=True)
                    results.append({'name': f.filename, 'error': err_msg})
                    continue
                bypass_warning = f'토큰 검증 우회(강제 업로드): {err_msg}'
            else:
                # 토큰 유효 → 분기 일치 확인
                tok_year = (tok['payload'] or {}).get('year')
                if tok_year and tok_year != year:
                    err_msg = (f'이 파일은 {tok_year} 배포본입니다. {year}용 파일을 받아주세요. '
                               f'(옛 분기 파일 재활용 차단)')
                    if not allow_bypass:
                        save_path.unlink(missing_ok=True)
                        results.append({'name': f.filename, 'error': err_msg})
                        continue
                    bypass_warning = f'분기 불일치 우회(강제 업로드): {err_msg}'

            # 중앙 관리 환율이 입력돼 있으면 우선 적용 (없으면 패키지 환율)
            data = extract(
                str(save_path),
                central_rates_lookup=lambda cur: _get_central_rates_for(year, cur),
            )

            # ─── 토큰의 회사명과 추출된 회사명 일치 검증 ───
            if tok['ok'] and tok.get('payload'):
                tok_company = tok['payload'].get('company') or ''
                extracted_company = data.get('company') or ''
                if (tok_company and extracted_company
                        and _norm_company_name(tok_company) != _norm_company_name(extracted_company)):
                    err_msg = (f'이 파일은 "{tok_company}" 배포본입니다. '
                               f'"{extracted_company}" 으로 업로드할 수 없습니다.')
                    if not allow_bypass:
                        save_path.unlink(missing_ok=True)
                        results.append({'name': f.filename, 'error': err_msg})
                        continue
                    bypass_warning = f'회사 불일치 우회(강제 업로드): {err_msg}'

            # Index!C12 Error 개수 검증
            err_cnt = data.get('index_error_count')
            if err_cnt is not None and err_cnt != 0:
                save_path.unlink(missing_ok=True)
                results.append({
                    'name': f.filename,
                    'error': (f'Error {err_cnt}건 감지. 파일이 제출가능한 상태인지 Cover시트를 확인하세요 '
                              f'(Please check the Cover sheet to see if the file is ready for submission)')
                })
                continue

            # Cover!C9(year) / Cover!F9(quarter) 검증
            sel_m = re.match(r'^(\d{4})-([1-4])Q$', year)
            sel_year = sel_m.group(1) if sel_m else None
            sel_quarter = sel_m.group(2) if sel_m else None
            cy, cq = data.get('cover_year'), data.get('cover_quarter')

            if not cy or not cq:
                save_path.unlink(missing_ok=True)
                results.append({
                    'name': f.filename,
                    'error': f'Cover 시트에서 결산연도(C9)/분기(F9)를 읽을 수 없습니다. (year={cy}, quarter={cq})'
                })
                continue

            if cy != sel_year or cq != sel_quarter:
                save_path.unlink(missing_ok=True)
                results.append({
                    'name': f.filename,
                    'error': (f'선택한 결산기간({sel_year}년 {sel_quarter}분기)과 '
                              f'파일의 Cover 값({cy}년 {cq}분기)이 일치하지 않습니다.')
                })
                continue

            # 담당 회사 권한 확인
            if not _can_access_company(session.get('username'), data['company']):
                save_path.unlink(missing_ok=True)
                results.append({
                    'name': f.filename,
                    'error': f'담당 회사가 아닙니다: {data["company"]} (관리자에게 문의하세요)',
                })
                continue

            target_norm = _norm_company_name(data['company'])
            entry = {
                'id': uid,
                'original_name': f.filename,
                'path': str(save_path),
                'company': data['company'],
                'year': year,
                'uploaded_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'uploaded_by': session.get('username') or '',
                'extracted': data,
                'sheet_summary': {
                    s: len(rows) for s, rows in data['sheets'].items() if rows
                },
                'comment': '',
                'comment_updated_at': '',
                'comment_updated_by': '',
            }
            # 전역 uploaded_files 의 읽기-수정-쓰기는 threaded 서버에서 경쟁이 나므로
            # 스냅샷 저장과 동일한 _state_threadlock 으로 직렬화한다 (lost update 방지).
            replaced_old = []
            with _state_threadlock:
                # 동일 (회사, 연도) 기존 업로드가 있으면 자동 교체 (중복 누적 방지)
                # 교체 시 기존 코멘트는 새 entry로 인계 — 자회사가 수정본을 올려도 코멘트 보존.
                carry_comment = None  # 기존 코멘트 인계용
                new_uploads_list = []
                for old in uploaded_files:
                    if (old.get('year') == year
                            and _norm_company_name(old.get('company', '')) == target_norm):
                        # 코멘트가 있으면 인계 (가장 최근 매칭 1건만 사용)
                        if old.get('comment'):
                            carry_comment = {
                                'comment': old.get('comment') or '',
                                'comment_updated_at': old.get('comment_updated_at') or '',
                                'comment_updated_by': old.get('comment_updated_by') or '',
                            }
                        # 디스크 파일 정리
                        try:
                            Path(old.get('path', '')).unlink(missing_ok=True)
                        except Exception:
                            pass
                        replaced_old.append(old.get('original_name'))
                    else:
                        new_uploads_list.append(old)
                if carry_comment:
                    entry.update(carry_comment)
                uploaded_files[:] = new_uploads_list
                uploaded_files.append(entry)
            _save_state()

            # 부호·정합성 경고 — 차단은 아니고 사용자에게 알려서 확인하도록
            try:
                sign_warnings = validate_local_vs_value_signs(data)
            except Exception:
                sign_warnings = []

            results.append({
                'id': uid,
                'name': f.filename,
                'company': data['company'],
                'replaced': replaced_old,    # 교체된 구파일 이름 (UI에 표시 가능)
                'currency': data.get('currency'),
                'fx_rate': data.get('fx_rate'),
                'sheets': entry['sheet_summary'],
                # 토큰 검증 우회한 경우 사용자에게 경고 노출 (우회 권한자만 발생)
                **({'warning': bypass_warning} if bypass_warning else {}),
                # 현지통화 vs 환산값 부호/정합성 경고 (있으면 모달에서 ⚠로 표시)
                **({'sign_warnings': sign_warnings} if sign_warnings else {}),
            })
        except Exception as e:
            err_text = f'{type(e).__name__}: {e}'
            print(f'[업로드 실패] {getattr(f, "filename", "?")}\n{traceback.format_exc()}',
                  file=sys.stderr, flush=True)
            if save_path is not None:
                try:
                    save_path.unlink(missing_ok=True)
                except Exception:
                    pass
            results.append({'name': getattr(f, 'filename', '알 수 없음'), 'error': err_text})

    return jsonify({'uploaded': results, 'total': len(uploaded_files)})


GROUP_INFO_PATH = Path('그룹정보.xlsx')


def _parse_group_info(path_or_bytes):
    """그룹정보 엑셀 → {그룹명: [회사명, ...]}. 헤더(A열에 COMPANY) 아래를 읽는다."""
    import io as _io
    from openpyxl import load_workbook as _lw
    src = _io.BytesIO(path_or_bytes) if isinstance(path_or_bytes, bytes) else str(path_or_bytes)
    wb = _lw(src, data_only=True, read_only=True)
    try:
        ws = wb.active
        groups = {}
        header_found = False
        for row in ws.iter_rows(values_only=True):
            if not row:
                continue
            # 헤더 행 탐색: A열에 'COMPANY' 포함된 행
            if not header_found:
                if row[0] and 'COMPANY' in str(row[0]).upper():
                    header_found = True
                continue
            # 엑셀 셀에 줄바꿈이 섞여 들어오는 경우가 있어 연속 공백을 한 칸으로 정리
            company = re.sub(r'\s+', ' ', str(row[0])).strip() if row[0] not in (None, '') else ''
            group = (re.sub(r'\s+', ' ', str(row[1])).strip()
                     if len(row) > 1 and row[1] not in (None, '') else '')
            if company and group:
                groups.setdefault(group, []).append(company)
        if not header_found:
            raise ValueError("헤더를 찾지 못했습니다. A열에 'COMPANY'가 들어간 머리글 행이 필요합니다.")
        return groups
    finally:
        wb.close()


@app.route('/groups')
@login_required
def get_groups():
    """그룹정보.xlsx를 읽어 {그룹명: [회사명, ...]} 형태로 반환."""
    if not GROUP_INFO_PATH.exists():
        return jsonify({'groups': {}})
    try:
        return jsonify({'groups': _parse_group_info(GROUP_INFO_PATH)})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/admin/group-info/status')
@admin_required
def admin_group_info_status():
    """현재 등록된 그룹정보 요약 — 화면에서 잘 올라갔는지 바로 확인용."""
    if not GROUP_INFO_PATH.exists():
        return jsonify({'exists': False})
    try:
        groups = _parse_group_info(GROUP_INFO_PATH)
        st = GROUP_INFO_PATH.stat()
        return jsonify({
            'exists': True,
            'updated_at': datetime.fromtimestamp(st.st_mtime).strftime('%Y-%m-%d %H:%M'),
            'size_kb': round(st.st_size / 1024),
            'total': sum(len(v) for v in groups.values()),
            'groups': [{'name': g, 'count': len(v)} for g, v in groups.items()],
        })
    except Exception as e:
        return jsonify({'exists': True, 'error': str(e)}), 200


@app.route('/admin/group-info/download')
@admin_required
def admin_download_group_info():
    """현재 등록된 그룹정보 파일 내려받기 — 고쳐서 다시 올릴 수 있도록."""
    if not GROUP_INFO_PATH.exists():
        return jsonify({'error': '등록된 그룹정보 파일이 없습니다.'}), 404
    return send_file(GROUP_INFO_PATH.resolve(), as_attachment=True,
                     download_name='그룹정보.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/admin/group-info', methods=['POST'])
@admin_required
def admin_upload_group_info():
    """그룹정보.xlsx 교체 — 파싱에 성공한 경우에만 반영하고 이전 파일은 백업해 둔다."""
    f = request.files.get('file')
    if not f or not (f.filename or '').lower().endswith(('.xlsx', '.xlsm')):
        return jsonify({'ok': False, 'error': 'xlsx/xlsm 파일을 선택하세요.'}), 400
    data = f.read()
    try:
        groups = _parse_group_info(data)
    except Exception as e:
        return jsonify({'ok': False, 'error': f'파일을 읽지 못했습니다 — {e}'}), 400
    if not groups:
        return jsonify({'ok': False, 'error': '회사·그룹 데이터가 한 건도 없습니다. A열 회사명, B열 그룹명을 확인하세요.'}), 400
    try:
        if GROUP_INFO_PATH.exists():
            GROUP_INFO_PATH.replace(GROUP_INFO_PATH.with_suffix('.bak.xlsx'))
        GROUP_INFO_PATH.write_bytes(data)
    except OSError as e:
        return jsonify({'ok': False, 'error': f'저장 실패: {e}'}), 500
    return jsonify({'ok': True, 'total': sum(len(v) for v in groups.values()),
                    'groups': [{'name': g, 'count': len(v)} for g, v in groups.items()]})


@app.route('/submission-status')
@login_required
def submission_status():
    year = request.args.get('year')
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400

    # 업로드 대상 회사목록은 회사 마스터(company_master.json) 기준.
    # (최초 1회 필수제출회사리스트.xlsx 에서 자동 시드됨)
    required = _company_required_names(active_only=True)

    uploaded_by_company = {}
    for f in uploaded_files:
        if f.get('year') != year:
            continue
        key = _norm_company_name(f.get('company'))
        if not key:
            continue
        uploaded_by_company.setdefault(key, []).append({
            'company': f.get('company', ''),
            'name': f.get('original_name', ''),
            'uploaded_at': f.get('uploaded_at', ''),
        })

    submitted_items = []
    missing_items = []
    for company in required:
        uploads = uploaded_by_company.get(_norm_company_name(company), [])
        # 회사별 업로드 목록도 최신순으로 정렬
        uploads.sort(key=lambda u: u.get('uploaded_at') or '', reverse=True)
        entry = {
            'company': company,
            'submitted': bool(uploads),
            'uploads': uploads,
        }
        if uploads:
            submitted_items.append(entry)
        else:
            missing_items.append(entry)

    # 제출 회사: 가장 최근 업로드일시 기준 내림차순
    submitted_items.sort(
        key=lambda it: it['uploads'][0].get('uploaded_at') or '',
        reverse=True,
    )
    # 미제출 회사는 필수리스트 순서 유지 (이미 그 순서로 append됨)
    items = submitted_items + missing_items
    submitted_count = len(submitted_items)

    return jsonify({
        'year': year,
        'total': len(items),
        'submitted': submitted_count,
        'missing': len(items) - submitted_count,
        'items': items,
    })


@app.route('/files', methods=['GET'])
@login_required
def list_files():
    year = request.args.get('year')
    username = session.get('username')
    # 최신 업로드가 위로 오도록 uploaded_at 내림차순 정렬
    visible = [
        f for f in uploaded_files
        if (not year or f.get('year') == year)
        and _can_access_company(username, f.get('company', ''))
    ]
    visible.sort(key=lambda f: f.get('uploaded_at') or '', reverse=True)
    is_admin_user = _is_admin(username)
    return jsonify([
        {
            'id': f['id'],
            'name': f['original_name'],
            'company': f['company'],
            'year': f.get('year'),
            'currency': f['extracted'].get('currency'),
            'fx_rate': f['extracted'].get('fx_rate'),
            'uploaded_at': f.get('uploaded_at', ''),
            'uploaded_by': f.get('uploaded_by', ''),
            'sheets': f['sheet_summary'],
            'comment': f.get('comment', '') or '',
            'comment_updated_at': f.get('comment_updated_at', '') or '',
            'comment_updated_by': f.get('comment_updated_by', '') or '',
            # 클라이언트가 편집 버튼 노출 여부를 결정할 수 있도록 권한 플래그 동봉
            'can_edit_comment': _can_edit_comment(f, username),
        }
        for f in visible
    ])


@app.route('/files/reanalyze', methods=['POST'])
@login_required
@require_permission('files.reanalyze')
def reanalyze_all():
    """전체 재분석 (하위호환용 유지)."""
    year = request.args.get('year')
    results = {'ok': [], 'failed': []}
    targets = [e for e in uploaded_files if not year or e.get('year') == year]
    for entry in targets:
        try:
            entry_year = entry.get('year')
            data = extract(
                entry['path'],
                central_rates_lookup=lambda cur, _y=entry_year: _get_central_rates_for(_y, cur),
            )
            entry['extracted'] = data
            entry['company'] = data['company']
            entry['sheet_summary'] = {
                s: len(rows) for s, rows in data['sheets'].items() if rows
            }
            results['ok'].append(entry['original_name'])
        except Exception as e:
            print(f'[재분석 실패] {entry["original_name"]}: {e}',
                  file=sys.stderr, flush=True)
            results['failed'].append({'name': entry['original_name'], 'error': str(e)})
    _save_state()
    return jsonify(results)


@app.route('/files/<uid:uid>/reanalyze', methods=['POST'])
@login_required
@require_permission('files.reanalyze')
def reanalyze_one(uid):
    """단일 파일 재분석 — 프론트엔드 진행 모달용."""
    entry = next((f for f in uploaded_files if f['id'] == uid), None)
    if not entry:
        return jsonify({'error': '파일을 찾을 수 없습니다.'}), 404
    try:
        entry_year = entry.get('year')
        data = extract(
            entry['path'],
            central_rates_lookup=lambda cur: _get_central_rates_for(entry_year, cur),
        )
        entry['extracted'] = data
        entry['company'] = data['company']
        entry['sheet_summary'] = {
            s: len(rows) for s, rows in data['sheets'].items() if rows
        }
        _save_state()
        # 부호·정합성 경고 (업로드와 동일)
        try:
            sign_warnings = validate_local_vs_value_signs(data)
        except Exception:
            sign_warnings = []
        return jsonify({
            'ok': True,
            'company': data['company'],
            'currency': data.get('currency'),
            'fx_rate': data.get('fx_rate'),
            'sheets': entry['sheet_summary'],
            **({'sign_warnings': sign_warnings} if sign_warnings else {}),
        })
    except Exception as e:
        print(f'[재분석 실패] {entry["original_name"]}: {e}',
              file=sys.stderr, flush=True)
        return jsonify({'error': f'{type(e).__name__}: {e}'}), 500


@app.route('/files', methods=['DELETE'])
@require_permission('files.delete')
def delete_all_files():
    global uploaded_files
    year = request.args.get('year')
    if not year:
        return jsonify({'error': '연도를 지정해주세요.'}), 400
    with _state_threadlock:
        to_delete = [f for f in uploaded_files if f.get('year') == year]
        for entry in to_delete:
            Path(entry['path']).unlink(missing_ok=True)
        uploaded_files = [f for f in uploaded_files if f.get('year') != year]
    _save_state()
    return jsonify({'ok': True, 'deleted': len(to_delete)})


@app.route('/files/<uid:uid>/download')
@login_required
def download_uploaded_file(uid):
    entry = next((f for f in uploaded_files if f['id'] == uid), None)
    if not entry:
        return '파일을 찾을 수 없습니다.', 404
    if not _can_access_company(session.get('username'), entry.get('company', '')):
        return '담당 회사가 아닙니다.', 403
    path = Path(entry['path'])
    if not path.exists():
        return '파일이 서버에 존재하지 않습니다.', 404
    return send_file(str(path.resolve()), as_attachment=True,
                     download_name=entry['original_name'])


@app.route('/files/download-zip')
@login_required
def download_uploaded_files_zip():
    """업로드된 패키지를 ZIP으로 일괄 다운로드.

    쿼리:
      · year=YYYY-NQ   (필수)
      · ids=<JSON 배열> 또는 콤마구분 문자열  (선택 — 없으면 해당 기간 전체)

    동작:
      · 담당 회사가 아닌 파일은 자동 스킵 (사용자 권한 범위 안에서만 묶음)
      · 파일이 디스크에 없으면 스킵
      · 같은 이름이 충돌하면 ' (2).xlsm' 식으로 자동 넘버링
    """
    import zipfile
    year = (request.args.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산연도를 선택해주세요.'}), 400

    # ids 파라미터 파싱 — JSON 배열 또는 콤마구분 모두 허용
    raw_ids = (request.args.get('ids') or '').strip()
    id_set = None
    if raw_ids:
        try:
            parsed = json.loads(raw_ids)
            if isinstance(parsed, list):
                id_set = {str(x) for x in parsed}
        except Exception:
            id_set = {x.strip() for x in raw_ids.split(',') if x.strip()}

    username = session.get('username')
    targets = []
    for f in uploaded_files:
        if f.get('year') != year:
            continue
        if id_set is not None and f.get('id') not in id_set:
            continue
        if not _can_access_company(username, f.get('company', '')):
            continue
        p = Path(f['path'])
        if not p.exists():
            continue
        targets.append((f, p))

    if not targets:
        return jsonify({'error': '다운로드 가능한 파일이 없습니다.'}), 404

    buf = io.BytesIO()
    used_names = {}
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        for entry, path in targets:
            name = entry.get('original_name') or path.name
            if name in used_names:
                used_names[name] += 1
                stem = Path(name).stem
                suffix = Path(name).suffix
                arc = f"{stem} ({used_names[name]}){suffix}"
            else:
                used_names[name] = 1
                arc = name
            zf.write(str(path.resolve()), arc)

    buf.seek(0)
    safe_year = re.sub(r'[\\/:*?"<>|]', '_', year)
    zip_name = f'패키지_{safe_year}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.zip'
    return send_file(
        buf, as_attachment=True,
        download_name=zip_name,
        mimetype='application/zip',
    )


@app.route('/files/<uid:uid>', methods=['DELETE'])
@require_permission('files.delete')
def delete_file(uid):
    global uploaded_files
    with _state_threadlock:
        entry = next((f for f in uploaded_files if f['id'] == uid), None)
        if not entry:
            return jsonify({'error': '파일을 찾을 수 없습니다.'}), 404
        Path(entry['path']).unlink(missing_ok=True)
        uploaded_files = [f for f in uploaded_files if f['id'] != uid]
    _save_state()
    return jsonify({'ok': True})


# ─── 업로드 파일 코멘트 (업로드 후 편집·조회) ─────────────────────────────────
# 자회사 담당자가 업로드 후 특이사항을 기록할 수 있도록.
# 권한: 업로드한 본인(uploaded_by) 또는 관리자만 수정 가능. 조회는 누구나.
# 동일 (회사, 연도) 재업로드 시 코멘트는 업로드 핸들러에서 자동 인계됨.

def _can_edit_comment(entry: dict, username: str) -> bool:
    """코멘트 수정 권한.

    업로더 본인만 쓸 수 있으면, 담당자가 바뀌거나 연결담당자가 대신 올려준
    경우 정작 그 회사 담당자가 메모를 남길 수 없다. 그 회사 패키지에 접근할
    수 있고 업로드 권한이 있는 사용자면 쓸 수 있게 한다(조회전용 제외).
    """
    if not entry or not username:
        return False
    if _is_admin(username):
        return True
    if (entry.get('uploaded_by') or '') == username:
        return True
    return (_has_permission(username, 'files.upload')
            and _can_access_company(username, entry.get('company', '')))


@app.route('/files/<uid:uid>/comment', methods=['PUT'])
@login_required
def update_file_comment(uid):
    entry = next((f for f in uploaded_files if f['id'] == uid), None)
    if not entry:
        return jsonify({'error': '파일을 찾을 수 없습니다.'}), 404
    username = session.get('username')
    if not _can_access_company(username, entry.get('company', '')):
        return jsonify({'error': '해당 회사 파일에 접근 권한이 없습니다.'}), 403
    if not _can_edit_comment(entry, username):
        return jsonify({'error': '본인이 업로드한 파일이거나 관리자만 코멘트를 수정할 수 있습니다.'}), 403

    body = request.get_json(silent=True) or {}
    new_comment = (body.get('comment') or '').strip()
    # 길이 상한 — 너무 긴 텍스트로 _state.json 부풀리는 것 방지
    if len(new_comment) > 4000:
        return jsonify({'error': '코멘트는 4,000자를 넘을 수 없습니다.'}), 400

    entry['comment'] = new_comment
    entry['comment_updated_at'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    entry['comment_updated_by'] = username or ''
    _save_state()
    return jsonify({
        'ok': True,
        'comment': entry['comment'],
        'comment_updated_at': entry['comment_updated_at'],
        'comment_updated_by': entry['comment_updated_by'],
    })


@app.route('/aggregate', methods=['POST'])
@login_required
@require_permission('aggregate.run')
def run_aggregate():
    year = (request.args.get('year') or request.form.get('year') or '').strip()
    if not _valid_year(year):
        return jsonify({'error': '유효한 결산연도를 선택해주세요.'}), 400

    # 선택된 파일 ID 목록 (없으면 전체)
    ids_json = (request.form.get('ids') or request.args.get('ids') or '').strip()
    selected_ids = None
    if ids_json:
        try:
            selected_ids = set(json.loads(ids_json))
        except Exception:
            return jsonify({'error': '파일 선택 정보가 올바르지 않습니다.'}), 400

    files_for_year = [f for f in uploaded_files if f.get('year') == year]
    if selected_ids is not None:
        files_for_year = [f for f in files_for_year if f['id'] in selected_ids]

    if len(files_for_year) < 1:
        return jsonify({'error': '합산할 파일이 없습니다. 파일을 1개 이상 선택해주세요.'}), 400

    # 통화(국가) 기준 정렬: KRW(국내) → 그 외 통화 알파벳순 → 회사명 가나다순
    def _country_sort_key(f):
        cur = ((f.get('extracted') or {}).get('currency') or 'ZZZ').upper()
        co = f.get('company') or ''
        krw_priority = 0 if cur == 'KRW' else 1
        return (krw_priority, cur, co)
    files_for_year.sort(key=_country_sort_key)

    try:
        extracted_list = [f['extracted'] for f in files_for_year]
        agg = aggregate(extracted_list)

        # WCE 자본 항목 대체 + 3400104 차대 조정
        agg = _apply_wce_to_aggregation(agg, year)

        out_name = f'통합합산결과_{year}_{len(files_for_year)}개사.xlsx'
        out_path = RESULTS_DIR / out_name
        write_excel(agg, extracted_list, str(out_path))

        # 회사별 전기 비교 (동기 환율 매칭) — 별도 산출물
        compare_out_name = f'회사별_전기비교_{year}_{len(files_for_year)}개사.xlsx'
        compare_out_path = RESULTS_DIR / compare_out_name
        same_q_rates = _get_same_q_fx_for_period(year)
        prior_same_q_label = _prior_same_q_period(year)
        try:
            build_company_compare(
                year=year,
                files_for_year=files_for_year,
                same_q_rates=same_q_rates,
                prior_period_label=prior_same_q_label,
                output_path=str(compare_out_path),
                aggregated_bs=agg['sheets'].get('BS'),   # WCE 적용된 BS by_company
            )
        except Exception as e:
            print(f'[경고] 회사별 전기비교 엑셀 생성 실패: {e}')
            compare_out_name = None

        companies = agg['companies']
        bs_data  = agg['sheets'].get('BS', {})
        pl_data  = agg['sheets'].get('PL_MF', {})
        cf2_conn = agg['sheets'].get('CF2_연결', {})
        cf3_conn = agg['sheets'].get('CF3_연결', {})

        # 헬퍼: 특정 코드의 회사별+합계+비교합계
        def _pick(sheet, code, fallback_kor='', fallback_eng=''):
            info = sheet.get(code, {})
            return {
                'code': code,
                'kor': info.get('kor', fallback_kor),
                'eng': info.get('eng', fallback_eng),
                'companies': info.get('by_company', {}),
                'total': info.get('total', 0) or 0,
                'compare_total': info.get('compare_total', 0) or 0,
            }

        # ─── BS 미리보기: 자산/부채/자본 총계 + 차입금총계 + 내부/외부차입금 + 부채비율 ───
        # 기본 총계 (윗줄)
        total_assets = _pick(bs_data, '1000000', '자산총계', 'Total Assets')
        total_liab   = _pick(bs_data, '2000000', '부채총계', 'Total Liabilities')
        total_eq     = _pick(bs_data, '3000000', '자본총계', 'Total Equity')
        for row in (total_assets, total_liab, total_eq):
            row['dash_row'] = 0  # 윗줄
        bs_preview = [total_assets, total_liab, total_eq]

        # 차입금총계 (기준은 BORROWING_CODES 한 곳에서 관리 — 계열사별 실적과 공유)
        DEBT_CODES = BORROWING_CODES
        debt_by_co     = {c: 0.0 for c in companies}
        debt_cmp_by_co = {c: 0.0 for c in companies}
        debt_total     = 0.0
        debt_cmp_total = 0.0
        for dc in DEBT_CODES:
            info = bs_data.get(dc, {})
            for co, v in (info.get('by_company', {}) or {}).items():
                debt_by_co[co] = debt_by_co.get(co, 0) + (v or 0)
            for co, v in (info.get('compare_by_company', {}) or {}).items():
                debt_cmp_by_co[co] = debt_cmp_by_co.get(co, 0) + (v or 0)
            debt_total     += info.get('total', 0) or 0
            debt_cmp_total += info.get('compare_total', 0) or 0

        # 내부차입금
        #   total        = CF2_연결 + CF3_연결 의 '기말' 행 합산 (당기 기말잔액)
        #   compare_total = CF2_연결 + CF3_연결 의 '기초' 행 합산 (전기 기말 = 당기 기초잔액)
        # CF1/CF2/CF3 키 형식: '{code}::{label}'
        internal_by_co     = {c: 0.0 for c in companies}
        internal_cmp_by_co = {c: 0.0 for c in companies}
        internal_total     = 0.0
        internal_cmp_total = 0.0
        for conn_sheet in (cf2_conn, cf3_conn):
            for key, info in conn_sheet.items():
                label = key.split('::', 1)[1] if '::' in key else ''
                if '기말' in label:
                    for co, v in (info.get('by_company', {}) or {}).items():
                        internal_by_co[co] = internal_by_co.get(co, 0) + (v or 0)
                    internal_total += info.get('total', 0) or 0
                elif '기초' in label:
                    for co, v in (info.get('by_company', {}) or {}).items():
                        internal_cmp_by_co[co] = internal_cmp_by_co.get(co, 0) + (v or 0)
                    internal_cmp_total += info.get('total', 0) or 0

        # 내부차입금 캡 처리: CF3 기초금액이 PY 시트 BS값과 불일치하는 경우
        # (소스 파일 데이터 오류) 내부차입금이 차입금총계를 초과할 수 없도록 보정
        for c in companies:
            # 당기: 내부 ≤ 총차입금
            d_cur = debt_by_co.get(c, 0) or 0
            i_cur = internal_by_co.get(c, 0) or 0
            if i_cur > d_cur:
                internal_by_co[c] = d_cur
            # 전기: 내부 ≤ 총차입금
            d_cmp = debt_cmp_by_co.get(c, 0) or 0
            i_cmp = internal_cmp_by_co.get(c, 0) or 0
            if i_cmp > d_cmp:
                internal_cmp_by_co[c] = d_cmp

        # 캡 적용 후 합계 재계산
        internal_total     = sum(internal_by_co.values())
        internal_cmp_total = sum(internal_cmp_by_co.values())

        # 외부차입금 = 차입금총계 - 내부차입금  (당기/전기 각각 동일 기간끼리 차감)
        external_by_co     = {c: (debt_by_co.get(c, 0) or 0) - (internal_by_co.get(c, 0) or 0)
                               for c in companies}
        external_cmp_by_co = {c: (debt_cmp_by_co.get(c, 0) or 0) - (internal_cmp_by_co.get(c, 0) or 0)
                               for c in companies}
        external_total     = debt_total     - internal_total
        external_cmp_total = debt_cmp_total - internal_cmp_total

        # 차입금 그룹 3장 (가운뎃줄) — chart_group으로 합산 차트 패널에서 하나로 묶임
        bs_preview.append({
            'code': '차입금총계', 'kor': '차입금총계', 'eng': 'Total Borrowings',
            'companies': debt_by_co, 'total': debt_total, 'compare_total': debt_cmp_total,
            'derived': True, 'dash_row': 1, 'chart_group': 'debt_composition',
        })
        bs_preview.append({
            'code': '내부차입금', 'kor': '내부차입금', 'eng': 'Internal Borrowings',
            'companies': internal_by_co, 'total': internal_total, 'compare_total': internal_cmp_total,
            'compare_by_company': internal_cmp_by_co,
            'derived': True, 'dash_row': 1, 'chart_group': 'debt_composition',
        })
        bs_preview.append({
            'code': '외부차입금', 'kor': '외부차입금', 'eng': 'External Borrowings',
            'companies': external_by_co, 'total': external_total, 'compare_total': external_cmp_total,
            'derived': True, 'dash_row': 1, 'chart_group': 'debt_composition',
        })

        # 부채비율 = 부채 / 자본
        liab_total  = bs_preview[1]['total']
        eq_total    = bs_preview[2]['total']
        liab_cmp    = bs_preview[1]['compare_total']
        eq_cmp      = bs_preview[2]['compare_total']
        debt_ratio_by_co = {}
        for co in companies:
            liab_co = bs_data.get('2000000', {}).get('by_company', {}).get(co, 0) or 0
            eq_co   = bs_data.get('3000000', {}).get('by_company', {}).get(co, 0) or 0
            debt_ratio_by_co[co] = (liab_co / eq_co * 100) if eq_co else None
        bs_preview.append({
            'code': '부채비율', 'kor': '부채비율 (부채/자본)',
            'eng': 'Debt Ratio (%)',
            'companies': debt_ratio_by_co,
            'total':         (liab_total / eq_total * 100) if eq_total else None,
            'compare_total': (liab_cmp   / eq_cmp   * 100) if eq_cmp   else None,
            'is_ratio': True, 'derived': True, 'dash_row': 2,  # 맨 아랫줄
        })

        # ─── PL 미리보기 ───
        # (사용자 요청의 45000000은 4500000의 오타로 가정 — 두 키 모두 시도)
        PL_CODES = [
            ('4100000', '매출액',         'Net Sales'),
            ('4200000', '매출원가',       'Cost of Sales'),
            ('4700001', '매출총이익',     'Gross Profit'),
            ('4300000', '판매비와관리비', 'SG&A'),
            ('4700002', '영업이익',       'Operating Income'),
            ('4400000', '영업외수익',     'Non-Op Income'),
            ('4500000', '영업외비용',     'Non-Op Expense'),
            ('4800001', '법인세비용',     'Income Tax'),
            ('4700004', '당기순이익',     'Net Income'),
        ]
        pl_preview = []
        for code, kor, eng in PL_CODES:
            info = pl_data.get(code)
            # 대체 코드 탐색 (예: 4500000 없으면 45000000)
            if info is None and code == '4500000':
                info = pl_data.get('45000000')
            row = {
                'code': code, 'kor': kor, 'eng': eng,
                'companies': (info or {}).get('by_company', {}) or {c: 0 for c in companies},
                'total': (info or {}).get('total', 0) or 0,
                'compare_total': (info or {}).get('compare_total', 0) or 0,
            }
            pl_preview.append(row)

        # ─── PL 기본 집계 ───────────────────────────────────────────────────
        sales = pl_data.get('4100000', {}) or {}
        op    = pl_data.get('4700002', {}) or {}
        ni    = pl_data.get('4700004', {}) or {}

        sales_by = sales.get('by_company', {}) or {}
        op_by    = op.get('by_company', {}) or {}
        ni_by    = ni.get('by_company', {}) or {}

        s_tot, s_cmp = (sales.get('total') or 0), (sales.get('compare_total') or 0)
        o_tot, o_cmp = (op.get('total') or 0),    (op.get('compare_total') or 0)
        n_tot, n_cmp = (ni.get('total') or 0),    (ni.get('compare_total') or 0)

        def _ratio_by_co(num_by, den_by):
            out = {}
            for c in companies:
                n = num_by.get(c, 0) or 0
                d = den_by.get(c, 0) or 0
                out[c] = (n / d * 100) if d else None
            return out

        def _mk(code, kor, eng, by_co, total, cmp_total, **kw):
            return {'code': code, 'kor': kor, 'eng': eng,
                    'companies': by_co, 'total': total, 'compare_total': cmp_total, **kw}

        # ─── 신규 지표: CF 기반 ─────────────────────────────────────────────
        cf_data = agg['sheets'].get('CF', {})

        # 1. 영업활동현금흐름 (CF 시트 "Ⅰ. 영업활동으로 인한 현금흐름" 레이블)
        ocf_info = None
        for _key, _info in cf_data.items():
            if '영업활동' in _info.get('kor', '') and '현금흐름' in _info.get('kor', ''):
                ocf_info = _info; break
        ocf_total = (ocf_info.get('total', 0) or 0) if ocf_info else 0
        ocf_cmp   = (ocf_info.get('compare_total', 0) or 0) if ocf_info else 0
        ocf_by_co = dict(ocf_info.get('by_company', {}) or {}) if ocf_info else {c: 0 for c in companies}

        # 시스템 첫 결산연도에는 패키지에 전기 현금흐름표가 없어 비교값이 전부 0이다.
        # 0원 실적처럼 보이지 않도록 비교값을 비우고 사유를 함께 내려준다.
        cf_has_compare = any((_i.get('compare_total') or 0) for _i in cf_data.values())
        ocf_note = None
        if not cf_has_compare:
            ocf_cmp = None
            ocf_note = '첫 결산연도라 전기 현금흐름 자료가 없습니다.'

        # 2. 감가상각 합계 (EBITDA 구성 — CF 시트 코드 기반)
        DEPR_CODES = ['4300301', '5300301', '4300302', '5300302', '4300303', '5300303']
        depr_by_co = {c: 0.0 for c in companies}
        depr_total = 0.0
        for dc in DEPR_CODES:
            _info = cf_data.get(dc, {})
            for co, v in (_info.get('by_company', {}) or {}).items():
                depr_by_co[co] = depr_by_co.get(co, 0) + abs(v or 0)
            depr_total += abs(_info.get('total', 0) or 0)

        # EBITDA = 영업이익 + 감가상각 합계
        ebitda_by_co  = {c: (op_by.get(c, 0) or 0) + depr_by_co.get(c, 0) for c in companies}
        ebitda_total  = o_tot + depr_total
        ebitda_cmp    = None  # CF 전기 비교값 미확보 → delta 숨김

        # 3. 현금 (BS 1110101) 및 순차입금
        cash_info    = bs_data.get('1110101', {})
        cash_by_co   = {c: (cash_info.get('by_company', {}) or {}).get(c, 0) or 0 for c in companies}
        cash_total   = cash_info.get('total', 0) or 0
        cash_cmp     = cash_info.get('compare_total', 0) or 0

        net_debt_by_co = {c: (debt_by_co.get(c, 0) or 0) - cash_by_co.get(c, 0) for c in companies}
        net_debt_total = debt_total  - cash_total
        net_debt_cmp   = debt_cmp_total - cash_cmp

        # 4. 이자비용 (4500201+4500202) 및 이자보상배율
        INT_CODES = ['4500201', '4500202']
        int_by_co = {c: 0.0 for c in companies}
        int_total = 0.0
        int_cmp   = 0.0
        for ic in INT_CODES:
            _info = pl_data.get(ic, {})
            for co, v in (_info.get('by_company', {}) or {}).items():
                int_by_co[co] = int_by_co.get(co, 0) + abs(v or 0)
            int_total += abs(_info.get('total', 0) or 0)
            int_cmp   += abs(_info.get('compare_total', 0) or 0)

        icr_by_co = {c: ((op_by.get(c, 0) or 0) / int_by_co[c])
                     if int_by_co.get(c) else None for c in companies}
        icr_total = (o_tot / int_total) if int_total else None
        icr_cmp   = (o_cmp / int_cmp)   if int_cmp   else None

        # ─── 대시보드 3섹션 구조 ────────────────────────────────────────────
        dashboard = {
            # 수익성
            'profitability': [
                _mk('4100000',  '매출액',    'Net Sales',
                    sales_by, s_tot, s_cmp, dash_row=0),
                _mk('4700002',  '영업이익',  'Operating Income',
                    op_by, o_tot, o_cmp, dash_row=0),
                _mk('EBITDA',   'EBITDA',    'EBITDA',
                    ebitda_by_co, ebitda_total, ebitda_cmp,
                    derived=True, dash_row=0),
                _mk('4700004',  '당기순이익', 'Net Income',
                    ni_by, n_tot, n_cmp, dash_row=0),
                _mk('영업이익률', '영업이익률', 'Operating Margin (%)',
                    _ratio_by_co(op_by, sales_by),
                    (o_tot / s_tot * 100) if s_tot else None,
                    (o_cmp / s_cmp * 100) if s_cmp else None,
                    is_ratio=True, derived=True, dash_row=1, chart_group='margin_combo'),
                _mk('당기순이익률', '당기순이익률', 'Net Profit Margin (%)',
                    _ratio_by_co(ni_by, sales_by),
                    (n_tot / s_tot * 100) if s_tot else None,
                    (n_cmp / s_cmp * 100) if s_cmp else None,
                    is_ratio=True, derived=True, dash_row=1, chart_group='margin_combo'),
            ],
            # 재무안전성
            'safety': [
                _mk('1000000', '자산총계', 'Total Assets',
                    {c: bs_data.get('1000000',{}).get('by_company',{}).get(c, 0) for c in companies},
                    bs_data.get('1000000',{}).get('total', 0) or 0,
                    bs_data.get('1000000',{}).get('compare_total', 0) or 0, dash_row=0),
                _mk('2000000', '부채총계', 'Total Liabilities',
                    {c: bs_data.get('2000000',{}).get('by_company',{}).get(c, 0) for c in companies},
                    bs_data.get('2000000',{}).get('total', 0) or 0,
                    bs_data.get('2000000',{}).get('compare_total', 0) or 0, dash_row=0),
                _mk('3000000', '자본총계', 'Total Equity',
                    {c: bs_data.get('3000000',{}).get('by_company',{}).get(c, 0) for c in companies},
                    bs_data.get('3000000',{}).get('total', 0) or 0,
                    bs_data.get('3000000',{}).get('compare_total', 0) or 0, dash_row=0),
                _mk('부채비율', '부채비율', 'Debt Ratio (%)',
                    debt_ratio_by_co,
                    (liab_total / eq_total * 100) if eq_total else None,
                    (liab_cmp   / eq_cmp   * 100) if eq_cmp   else None,
                    is_ratio=True, derived=True, dash_row=0),
                # 차입금 그룹 (chart_group으로 합산 패널 병합)
                _mk('차입금총계', '차입금총계', 'Total Borrowings',
                    debt_by_co, debt_total, debt_cmp_total,
                    derived=True, dash_row=1, chart_group='debt_composition'),
                _mk('내부차입금', '내부차입금', 'Internal Borrowings',
                    internal_by_co, internal_total, internal_cmp_total,
                    derived=True, dash_row=1, chart_group='debt_composition'),
                _mk('외부차입금', '외부차입금', 'External Borrowings',
                    external_by_co, external_total, external_cmp_total,
                    derived=True, dash_row=1, chart_group='debt_composition'),
                _mk('순차입금', '순차입금', 'Net Debt',
                    net_debt_by_co, net_debt_total, net_debt_cmp,
                    derived=True, dash_row=1),
            ],
            # 현금흐름
            'cashflow': [
                _mk('OCF', '영업활동현금흐름', 'Operating Cash Flow',
                    ocf_by_co, ocf_total, ocf_cmp, dash_row=0,
                    **({'cmp_note': ocf_note,
                        'cmp_note_en': 'No prior-period cash flow data (first closing year).'}
                       if ocf_note else {})),
                _mk('이자보상배율', '이자보상배율', 'Interest Coverage (x)',
                    icr_by_co, icr_total, icr_cmp,
                    is_multiple=True, derived=True, dash_row=0),
            ],
        }

        return jsonify({
            'ok': True,
            'companies': companies,
            'file': out_name,
            'download_url': url_for('download_result', filename=out_name),
            'compare_file': compare_out_name,
            'compare_download_url': (
                url_for('download_result', filename=compare_out_name)
                if compare_out_name else None
            ),
            'compare_prior_label': prior_same_q_label,
            'bs_preview': bs_preview,
            'pl_preview': pl_preview,
            'dashboard': dashboard,
            'wce_adj': agg.get('wce_adj_log', []),
        })
    except Exception as e:
        return _json_error(e)


@app.route('/download/<filename>')
@login_required
def download_result(filename):
    # 경로 탈출 방지: filename은 단순 파일명만 허용 (Windows에서 %5C→\ 디코딩 등 차단)
    if '/' in filename or '\\' in filename or '..' in filename:
        return '잘못된 파일명입니다.', 400
    path = RESULTS_DIR / filename
    if not path.exists():
        return '파일을 찾을 수 없습니다.', 404
    return send_file(str(path.resolve()), as_attachment=True, download_name=filename)


def _build_main_dashboard_excel(dashboard: dict, companies: list, period: str) -> bytes:
    """경영 대시보드 payload(profitability/safety/cashflow) → 시각화 엑셀.
    연결대시보드 엑셀(_build_dashboard_excel)과 동일한 톤·스타일."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.label import DataLabelList

    EOK = 1e8
    NUM_EOK  = '#,##0"억";(#,##0)"억";"-"'
    PCT_LIT  = '#,##0.0"%";(#,##0.0)"%";"-"'    # 값이 이미 ×100 된 퍼센트 숫자
    MULT_LIT = '#,##0.00"배";(#,##0.00)"배";"-"'

    C_BRAND='1F3864'; C_BRAND_LIGHT='D9E1F2'; C_BG_CARD='F4F6FA'
    C_ACCENT_BLUE='4472C4'; C_ACCENT_GREEN='70AD47'; C_ACCENT_ORANGE='ED7D31'
    C_ACCENT_RED='C0504D'; C_TEXT_MUTED='6B7280'

    HDR_FILL = PatternFill('solid', start_color=C_BRAND)
    HDR_FONT = Font(bold=True, color='FFFFFF', name='맑은 고딕', size=11)
    SUB_FILL = PatternFill('solid', start_color=C_BRAND_LIGHT)
    SUB_FONT = Font(bold=True, color=C_BRAND, name='맑은 고딕', size=11)
    DATA_FONT = Font(name='맑은 고딕', size=10)
    TITLE_FONT = Font(bold=True, color=C_BRAND, size=18, name='맑은 고딕')
    SUBTITLE_FONT = Font(color=C_TEXT_MUTED, size=10, italic=True, name='맑은 고딕')
    THIN = Side(border_style='thin', color='BFBFBF')
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    def _style_header_row(ws, row, cols, start_col=1):
        for c in range(start_col, start_col + cols):
            cell = ws.cell(row, c)
            cell.font = HDR_FONT
            cell.fill = HDR_FILL
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = BORDER

    def _style_data_cell(cell, fmt=None, align=None):
        cell.font = DATA_FONT
        cell.border = BORDER
        if fmt:
            cell.number_format = fmt
        if align:
            cell.alignment = align

    def _put_title(ws, title, subtitle, span_cols):
        ws.row_dimensions[1].height = 30
        ws.row_dimensions[2].height = 18
        ws['A1'] = title
        ws['A1'].font = TITLE_FONT
        ws['A1'].alignment = Alignment(vertical='center')
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span_cols)
        ws['A2'] = subtitle
        ws['A2'].font = SUBTITLE_FONT
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span_cols)

    def _kpi_card(ws, row, col, span, label, value, value_fmt, compare, kind, accent):
        """KPI 카드 3행 블록 (라벨 / 값 / 전년대비)."""
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
        lc = ws.cell(row, col, label)
        lc.font = Font(bold=True, color='FFFFFF', name='맑은 고딕', size=10)
        lc.fill = PatternFill('solid', start_color=accent)
        lc.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        lc.border = BORDER
        for cc in range(col + 1, col + span):
            ws.cell(row, cc).fill = PatternFill('solid', start_color=accent)
            ws.cell(row, cc).border = BORDER

        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + span - 1)
        vc = ws.cell(row + 1, col, value)
        vc.font = Font(bold=True, color=C_BRAND, name='맑은 고딕', size=18)
        vc.fill = PatternFill('solid', start_color=C_BG_CARD)
        vc.alignment = Alignment(horizontal='right', vertical='center', indent=2)
        vc.number_format = value_fmt
        vc.border = BORDER
        for cc in range(col + 1, col + span):
            ws.cell(row + 1, cc).fill = PatternFill('solid', start_color=C_BG_CARD)
            ws.cell(row + 1, cc).border = BORDER

        ws.merge_cells(start_row=row + 2, start_column=col, end_row=row + 2, end_column=col + span - 1)
        if compare is None or compare == 0 or value is None:
            txt = ' '; color = C_TEXT_MUTED
        else:
            diff = value - compare
            color = C_ACCENT_GREEN if diff >= 0 else C_ACCENT_RED
            arrow = '▲' if diff >= 0 else '▼'
            if kind == 'amount':
                pct = (diff / compare) if compare else 0
                txt = f'전년 {compare:,.0f}억  {arrow} {abs(pct)*100:.1f}%'
            elif kind == 'ratio':
                txt = f'전년 {compare:,.1f}%  {arrow} {abs(diff):.1f}%p'
            else:  # multiple
                txt = f'전년 {compare:,.2f}배  {arrow} {abs(diff):.2f}'
        cc = ws.cell(row + 2, col, txt)
        cc.font = Font(color=color, name='맑은 고딕', size=9)
        cc.fill = PatternFill('solid', start_color=C_BG_CARD)
        cc.alignment = Alignment(horizontal='right', vertical='center', indent=2)
        cc.border = BORDER
        for cc2 in range(col + 1, col + span):
            ws.cell(row + 2, cc2).fill = PatternFill('solid', start_color=C_BG_CARD)
            ws.cell(row + 2, cc2).border = BORDER
        ws.row_dimensions[row].height = 22
        ws.row_dimensions[row + 1].height = 34
        ws.row_dimensions[row + 2].height = 18

    def _kind(r):
        if r.get('is_ratio'):    return 'ratio'
        if r.get('is_multiple'): return 'multiple'
        return 'amount'

    def _find(section_key, code):
        for r in (dashboard.get(section_key) or []):
            if r.get('code') == code:
                return r
        return None

    def _disp(r):
        """표시값(전체, 전년) — 단위 환산."""
        k = _kind(r)
        tot = r.get('total'); cmp_ = r.get('compare_total')
        if k == 'amount':
            return (None if tot is None else tot / EOK,
                    None if cmp_ is None else cmp_ / EOK)
        return (tot, cmp_)   # ratio/multiple 은 그대로(이미 % / 배 숫자)

    wb = Workbook()

    # ── 시트 1: 개요 (KPI 카드) ──────────────────────────────────
    ws = wb.active
    ws.title = '개요'
    _put_title(ws, f'경영 대시보드 — {period}',
               '단위: 억원  ·  합산 기준  ·  전년 동기 대비 변동 표시', span_cols=8)

    # (행, 시작열, label, section, code, kind, accent)
    CARD_GRID = [
        (4, 1, '매출액',         'profitability', '4100000', 'amount',   C_ACCENT_BLUE),
        (4, 3, '영업이익',       'profitability', '4700002', 'amount',   C_ACCENT_GREEN),
        (4, 5, '당기순이익',     'profitability', '4700004', 'amount',   C_ACCENT_GREEN),
        (4, 7, 'EBITDA',         'profitability', 'EBITDA',  'amount',   C_ACCENT_BLUE),
        (8, 1, '자산총계',       'safety',        '1000000', 'amount',   C_ACCENT_BLUE),
        (8, 3, '부채총계',       'safety',        '2000000', 'amount',   C_ACCENT_ORANGE),
        (8, 5, '자본총계',       'safety',        '3000000', 'amount',   C_ACCENT_GREEN),
        (8, 7, '차입금총계',     'safety',        '차입금총계', 'amount', C_ACCENT_RED),
        (12, 1, '영업이익률',    'profitability', '영업이익률', 'ratio',  C_ACCENT_GREEN),
        (12, 3, '부채비율',      'safety',        '부채비율',   'ratio',  C_ACCENT_ORANGE),
        (12, 5, '영업활동현금흐름', 'cashflow',   'OCF',       'amount',  C_ACCENT_BLUE),
        (12, 7, '이자보상배율',  'cashflow',      '이자보상배율', 'multiple', C_ACCENT_RED),
    ]
    fmt_for = {'amount': NUM_EOK, 'ratio': PCT_LIT, 'multiple': MULT_LIT}
    for row, col, lbl, sec, code, kind, ac in CARD_GRID:
        r = _find(sec, code)
        if not r:
            continue
        val, cmp_ = _disp(r)
        _kpi_card(ws, row, col, span=2, label=lbl, value=val,
                  value_fmt=fmt_for[kind], compare=cmp_, kind=kind, accent=ac)
    for c in range(1, 9):
        ws.column_dimensions[get_column_letter(c)].width = 14

    # ── 시트 2~4: 섹션별 표 + 차트 ───────────────────────────────
    SECTIONS = [
        ('profitability', '수익성',     C_ACCENT_GREEN),
        ('safety',        '재무안전성', C_ACCENT_BLUE),
        ('cashflow',      '현금흐름',   C_ACCENT_ORANGE),
    ]
    for sec_key, sec_title, _color in SECTIONS:
        rows = dashboard.get(sec_key) or []
        ws = wb.create_sheet(sec_title)
        _put_title(ws, sec_title, '전체 / 전년 / 증감 (금액 단위: 억원)', span_cols=6)

        amounts = [r for r in rows if _kind(r) == 'amount']
        ratios  = [r for r in rows if _kind(r) == 'ratio']
        mults   = [r for r in rows if _kind(r) == 'multiple']

        def _emit_block(r0, title, items, unit_fmt, delta_label, chart, chart_fmt):
            ws.cell(r0, 1, title).font = SUB_FONT
            ws.cell(r0, 1).fill = SUB_FILL
            ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=4)
            hdr = ['항목', '전체', '전년', delta_label]
            for i, h in enumerate(hdr, 1):
                ws.cell(r0 + 1, i, h)
            _style_header_row(ws, r0 + 1, 4)
            ds = r0 + 2
            for i, r in enumerate(items):
                rr = ds + i
                tot, cmp_ = _disp(r)
                ws.cell(rr, 1, r.get('kor') or r.get('code') or '')
                ws.cell(rr, 2, tot)
                ws.cell(rr, 3, cmp_)
                ws.cell(rr, 4, (tot - cmp_) if (tot is not None and cmp_ is not None) else None)
                _style_data_cell(ws.cell(rr, 1))
                _style_data_cell(ws.cell(rr, 2), unit_fmt)
                _style_data_cell(ws.cell(rr, 3), unit_fmt)
                _style_data_cell(ws.cell(rr, 4), unit_fmt)
            de = ds + len(items) - 1
            if chart and len(items) >= 1:
                ch = BarChart()
                ch.type = 'col'; ch.style = 11; ch.title = title
                ch.y_axis.number_format = chart_fmt
                data = Reference(ws, min_col=2, max_col=3, min_row=r0 + 1, max_row=de)
                cats = Reference(ws, min_col=1, min_row=ds, max_row=de)
                ch.add_data(data, titles_from_data=True)
                ch.set_categories(cats)
                ch.dataLabels = DataLabelList(showVal=True, showCatName=False,
                                              showSerName=False, showPercent=False,
                                              showLegendKey=False)
                ch.dataLabels.numFmt = chart_fmt
                ch.height = 9.0; ch.width = 14.0
                ws.add_chart(ch, f'F{r0}')
            return de

        cur = 4
        if amounts:
            cur = _emit_block(cur, '금액 지표 (억원)', amounts, NUM_EOK,
                              '증감(억)', True, '#,##0"억"') + 4
        if ratios:
            cur = _emit_block(cur, '비율 지표 (%)', ratios, PCT_LIT,
                              '증감(%p)', True, '#,##0.0"%"') + 4
        if mults:
            cur = _emit_block(cur, '배수 지표 (배)', mults, MULT_LIT,
                              '증감', False, '0.00"배"') + 4
        for c, w in enumerate([22, 14, 14, 14, 4, 14], 1):
            ws.column_dimensions[get_column_letter(c)].width = w

    # ── 시트 5: 회사별 상세 (금액 지표, 억원) ────────────────────
    ws = wb.create_sheet('회사별 상세')
    _put_title(ws, '회사별 상세', '개별 회사 단위 — 주요 금액 지표 (단위: 억원)', span_cols=8)

    CO_METRICS = [
        ('profitability', '4100000'),
        ('profitability', '4700002'),
        ('profitability', '4700004'),
        ('safety',        '1000000'),
        ('safety',        '2000000'),
        ('safety',        '3000000'),
        ('safety',        '차입금총계'),
        ('cashflow',      'OCF'),
    ]
    metric_cols = []
    for sec, code in CO_METRICS:
        r = _find(sec, code)
        if r and (r.get('companies') or {}):
            metric_cols.append(r)

    headers = ['회사'] + [f'{(r.get("kor") or r.get("code"))}(억)' for r in metric_cols]
    for i, h in enumerate(headers, 1):
        ws.cell(4, i, h)
    _style_header_row(ws, 4, len(headers))

    rr = 5
    for co in companies:
        ws.cell(rr, 1, co)
        _style_data_cell(ws.cell(rr, 1))
        for j, r in enumerate(metric_cols, start=2):
            v = (r.get('companies') or {}).get(co, 0) or 0
            ws.cell(rr, j, v / EOK)
            _style_data_cell(ws.cell(rr, j), NUM_EOK)
        rr += 1
    # 합계 행 (각 지표 total)
    ws.cell(rr, 1, '합계')
    ws.cell(rr, 1).font = Font(bold=True, color=C_BRAND, name='맑은 고딕', size=10)
    ws.cell(rr, 1).fill = SUB_FILL
    ws.cell(rr, 1).border = BORDER
    for j, r in enumerate(metric_cols, start=2):
        tot = r.get('total')
        ws.cell(rr, j, (tot / EOK) if tot is not None else None)
        c = ws.cell(rr, j)
        c.font = Font(bold=True, name='맑은 고딕', size=10, color=C_BRAND)
        c.fill = SUB_FILL
        c.border = BORDER
        c.number_format = NUM_EOK
        c.alignment = Alignment(horizontal='right', vertical='center')

    ws.column_dimensions['A'].width = 26
    for c in range(2, len(headers) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 14
    ws.freeze_panes = 'B5'

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


@app.route('/dashboard/excel', methods=['POST'])
@login_required
@require_permission('aggregate.run')
def dashboard_excel():
    """경영 대시보드(메인 합산 결과)를 시각화 엑셀로 다운로드.
    합산 응답의 dashboard JSON 을 그대로 전송받아 재계산 없이 엑셀화."""
    body = request.get_json(silent=True) or {}
    dashboard = body.get('dashboard') or {}
    companies = body.get('companies') or []
    period = (body.get('period') or YEARS_DATA.get('default') or '').strip()
    if not isinstance(dashboard, dict) or not any(
            dashboard.get(k) for k in ('profitability', 'safety', 'cashflow')):
        return jsonify({'error': '대시보드 데이터가 없습니다. 먼저 합산을 실행해주세요.'}), 400

    data = _build_main_dashboard_excel(dashboard, companies, period)
    safe_period = re.sub(r'[\\/:*?"<>|]', '_', period) or 'period'
    fname = f'경영대시보드_{safe_period}.xlsx'
    return send_file(io.BytesIO(data), as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ─── 연결정산 (연결조정분개 입력 + 최종 산출) ───────────────────────────────

def _norm_co_local(s):
    import re as _re
    return _re.sub(r'[\W_]+', '', str(s or '').casefold(), flags=_re.UNICODE)


def _files_for_group(year, company_names):
    """그룹 회사 리스트에 매칭되는 업로드 파일들 반환 (회사명 정규화 비교)."""
    targets = {_norm_co_local(c) for c in company_names}
    return [f for f in uploaded_files
            if f.get('year') == year
            and _norm_co_local(f.get('company', '')) in targets]


def _all_leaf_companies(group_id, period, _seen=None):
    """그룹과 모든 sub 그룹의 effective companies 합집합 (중복 제거, 순서 유지)."""
    _seen = set(_seen or [])
    if group_id in _seen:
        return []
    _seen.add(group_id)
    g = consol_get_group(group_id)
    if not g:
        return []
    out = list(consol_effective_companies(g, period))
    for inc_id in (g.get('included_groups') or []):
        out.extend(_all_leaf_companies(inc_id, period, _seen))
    seen, result = set(), []
    for c in out:
        if c not in seen:
            seen.add(c); result.append(c)
    return result


def _compute_global_sae_fund_adj(group_id, period):
    """글로벌세아 그룹 전용 — 직접 회사 + 모든 sub 그룹 leaf 회사들의
    CF1_연결/CF2_연결/CF3_연결 시트 데이터를 통합 aggregate 한 후
    cf_engine.compute_fund_adjustments_global_sae로 자금조정 dict 계산.

    반환: {cf_code: amount, ...} (해당 그룹의 파일이 하나도 없으면 빈 dict 반환)
    """
    all_companies = _all_leaf_companies(group_id, period)
    all_files = _files_for_group(period, all_companies)
    extracted_list = [f.get('extracted') for f in all_files if f.get('extracted')]
    if not extracted_list:
        return {}
    full_agg = aggregate(extracted_list)
    return cf_fund_adj_global_sae(full_agg)


@app.route('/consolidation')
@login_required
@require_permission('consol.compute')
def consolidation_index():
    """연결정산 메인 페이지."""
    year = request.args.get('year') or YEARS_DATA.get('default')
    if not _valid_year(year):
        year = YEARS_DATA.get('default')
    return render_template('consolidation.html',
                           year=year,
                           years=YEARS_DATA['years'],
                           locked_years=YEARS_DATA.get('locked', []),
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/consolidation/template')
@login_required
def consolidation_template():
    """연결 COA 템플릿 JSON."""
    tpl = consol_load_template()
    return jsonify(tpl)


@app.route('/consolidation/groups', methods=['GET'])
@login_required
def consolidation_groups_list():
    """모든 그룹 + 각 그룹별 해당 연도 업로드 회사 수.
    + 현재 사용자의 분개 관리 권한(can_manage_journal) 플래그.
    담당회사 제한이 있는 사용자에게는 본인 담당회사가 포함된 그룹만 노출.
    """
    year = request.args.get('year') or YEARS_DATA.get('default')
    groups = consol_list_groups()
    uname = session.get('username')
    # 조회·실행은 모든 그룹 허용 → 목록은 필터하지 않음.
    # 분개 업로드/삭제 가능 여부만 그룹별 플래그로 표시(담당 그룹 기준).
    for g in groups:
        g['can_manage_journal'] = _can_manage_group_journal(uname, g.get('id'))
    if year and _valid_year(year):
        for g in groups:
            # 해당 기간에 그룹에 속한 회사만 (company_periods로 since/until 적용)
            active = consol_effective_companies(g, year)
            files = _files_for_group(year, active)
            g['active_companies'] = active
            g['file_count'] = len(files)
            g['matched_companies'] = sorted({f.get('company', '') for f in files})
    return jsonify({'groups': groups})


@app.route('/consolidation/groups', methods=['POST'])
@require_permission('consol.groups')
def consolidation_groups_create():
    data = request.get_json(silent=True) or {}
    try:
        g = consol_upsert_group(name=data.get('name', ''),
                                companies=data.get('companies', []),
                                group_id=data.get('id'),
                                included_groups=data.get('included_groups', []))
        return jsonify({'ok': True, 'group': g})
    except ValueError as e:
        return jsonify({'error': str(e)}), 400


@app.route('/consolidation/groups/<group_id>', methods=['DELETE'])
@require_permission('consol.groups')
def consolidation_groups_delete(group_id):
    consol_delete_group(group_id)
    return jsonify({'ok': True})


@app.route('/consolidation/prior/<group_id>', methods=['GET'])
@login_required
@require_permission('consol.compute')
def consolidation_prior_get(group_id):
    """그룹별 전년 연결값 수기 입력 데이터 조회."""
    if not consol_get_group(group_id):
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    rec = consol_get_prior(group_id)
    return jsonify({
        'ok': True,
        'group_id': group_id,
        'bs_by_year': rec.get('bs_by_year') or {},
        'pl_by_period': rec.get('pl_by_period') or {},
        'bs_fields': PRIOR_BS_FIELDS,
        'pl_fields': PRIOR_PL_FIELDS,
        'updated_at': rec.get('updated_at') or '',
        'updated_by': rec.get('updated_by') or '',
    })


@app.route('/consolidation/prior/<group_id>', methods=['POST'])
@login_required
@require_permission('prior.edit')
def consolidation_prior_save(group_id):
    """그룹별 전년 연결값 수기 입력 저장. body: {bs_by_year, pl_by_period}."""
    if not consol_get_group(group_id):
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    body = request.get_json(silent=True) or {}

    def _clean_numbers(d, allowed_fields):
        """{key: {field: value}} 구조에서 허용된 필드만, 숫자로 변환. 빈/null은 None으로."""
        out = {}
        for k, sub in (d or {}).items():
            if not isinstance(sub, dict):
                continue
            row = {}
            for f in allowed_fields:
                v = sub.get(f)
                if v is None or v == '':
                    row[f] = None
                else:
                    try:
                        row[f] = float(str(v).replace(',', '').strip())
                    except (ValueError, TypeError):
                        row[f] = None
            out[k] = row
        return out

    bs_by_year   = _clean_numbers(body.get('bs_by_year'),   PRIOR_BS_FIELDS)
    pl_by_period = _clean_numbers(body.get('pl_by_period'), PRIOR_PL_FIELDS)

    rec = consol_set_prior(group_id, bs_by_year, pl_by_period, session.get('username') or '')
    return jsonify({
        'ok': True,
        'updated_at': rec.get('updated_at') or '',
        'updated_by': rec.get('updated_by') or '',
    })


@app.route('/consolidation/journal/<group_id>/<period>', methods=['GET'])
@login_required
@require_permission('consol.compute')
def consolidation_journal_get(group_id, period):
    """현재 등록된 분개 조회 (두 종류)."""
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    if not consol_get_group(group_id):
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    rec = consol_get_journal(group_id, period)
    return jsonify(rec or {
        'group_id': group_id, 'period': period,
        'adjustment_entries': [], 'intercompany_entries': [],
    })


@app.route('/consolidation/journal/<group_id>/<period>', methods=['DELETE'])
@login_required
@require_permission('consol.journal')
def consolidation_journal_delete(group_id, period):
    """?type=adjustment 또는 ?type=intercompany 로 특정 종류만 삭제. 미지정 시 전체."""
    if not _can_manage_group_journal(session.get('username'), group_id):
        return jsonify({'error': '담당 그룹이 아닙니다. 배정된 연결그룹의 분개만 삭제할 수 있습니다. '
                                 '(담당 그룹 지정은 관리자에게 문의하세요)'}), 403
    if _is_locked(period):
        return jsonify({
            'error': f'{period} 결산기간은 마감되어 분개를 삭제할 수 없습니다. '
                     f'(정말 수정하려면 결산기간 관리에서 {period} 마감을 해제한 뒤 진행)'
        }), 403
    jtype = (request.args.get('type') or '').strip().lower() or None
    if jtype not in (None, 'adjustment', 'intercompany'):
        return jsonify({'error': '잘못된 분개 종류'}), 400
    consol_delete_journal(group_id, period, journal_type=jtype)
    # 전체 삭제 시 원본 분개 파일도 함께 제거 (부분 삭제는 보관 유지 — 다른 시트 데이터가 그대로 남아있을 수 있음)
    if jtype is None:
        for old in JOURNAL_DIR.glob(f'{group_id}_{period}.*'):
            try:
                old.unlink()
            except OSError:
                pass
    return jsonify({'ok': True})


def _find_journal_file(group_id, period):
    """업로드된 분개 원본 파일 경로 반환 (확장자 무관). 없으면 None."""
    for p in JOURNAL_DIR.glob(f'{group_id}_{period}.*'):
        if p.is_file():
            return p
    return None


@app.route('/consolidation/journal/<group_id>/<period>/download')
@login_required
@require_permission('consol.compute')
def consolidation_journal_download(group_id, period):
    """업로드된 원본 분개 파일을 그대로 다운로드.

    원본 파일이 없으면 (예전 업로드 / 파일 유실) 저장된 entries로부터 재생성된 양식을 대신 반환.
    """
    if not _valid_year(period):
        return '유효하지 않은 결산기간', 400
    g = consol_get_group(group_id)
    if not g:
        return '존재하지 않는 그룹', 404

    path = _find_journal_file(group_id, period)
    if path is not None:
        ext = path.suffix.lower()
        fname = f'분개_{g["name"]}_{period}{ext}'
        return send_file(path, as_attachment=True, download_name=fname)

    # 폴백: 원본 파일이 없으면 entries로부터 새로 생성
    rec = consol_get_journal(group_id, period) or {}
    if not (rec.get('adjustment_entries') or rec.get('intercompany_entries')):
        return '업로드된 분개가 없습니다.', 404
    data = consol_make_journal_template(
        g['name'], period,
        adjustment_entries=rec.get('adjustment_entries') or [],
        intercompany_entries=rec.get('intercompany_entries') or [],
    )
    fname = f'분개_{g["name"]}_{period}.xlsx'
    return send_file(io.BytesIO(data), as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/consolidation/journal/<group_id>/<period>/template')
@login_required
@require_permission('consol.compute')
def consolidation_journal_template(group_id, period):
    """분개 입력용 빈 엑셀 양식 (2개 시트: 연결조정, 내부거래) 다운로드.

    업로드된 분개를 받으려면 별도 라우트 `/download` 사용.
    """
    if not _valid_year(period):
        return '유효하지 않은 결산기간', 400
    g = consol_get_group(group_id)
    if not g:
        return '존재하지 않는 그룹', 404
    data = consol_make_journal_template(
        g['name'], period,
        adjustment_entries=[],
        intercompany_entries=[],
    )
    fname = f'분개양식_{g["name"]}_{period}.xlsx'
    return send_file(io.BytesIO(data), as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/consolidation/journal/<group_id>/<period>/upload', methods=['POST'])
@login_required
@require_permission('consol.journal')
def consolidation_journal_upload(group_id, period):
    """분개 엑셀 업로드 — 한 파일에 두 시트(연결조정/내부거래)를 모두 인식.

    선택적 ?mode=replace (기본) / ?mode=partial (시트에 데이터 있는 것만 갱신).
    """
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    if not consol_get_group(group_id):
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_manage_group_journal(session.get('username'), group_id):
        return jsonify({'error': '담당 그룹이 아닙니다. 배정된 연결그룹의 분개만 업로드할 수 있습니다. '
                                 '(담당 그룹 지정은 관리자에게 문의하세요)'}), 403
    if _is_locked(period):
        return jsonify({
            'error': f'{period} 결산기간은 마감되어 분개를 업로드할 수 없습니다. '
                     f'다른 분기 자료를 올리려던 것은 아닌지 상단 결산기간을 확인하세요. '
                     f'(정말 수정하려면 결산기간 관리에서 {period} 마감을 해제한 뒤 진행)'
        }), 403

    f = request.files.get('file')
    if not f:
        return jsonify({'error': '파일이 첨부되지 않았습니다.'}), 400
    upload_ext = Path(f.filename).suffix.lower()
    if upload_ext not in ALLOWED_EXT:
        return jsonify({'error': '엑셀 파일(.xlsx/.xlsm/.xls)만 허용됩니다.'}), 400

    mode = (request.args.get('mode') or 'replace').lower()

    raw_bytes = f.read()                          # 원본 파일 보관용으로 재사용
    try:
        parsed = consol_parse_journal_excel(raw_bytes)
    except Exception as e:
        return jsonify({'error': f'분개 파싱 실패: {e}'}), 400

    adj = parsed.get('adjustment_entries') or []
    inter = parsed.get('intercompany_entries') or []

    # 금액은 있는데 코드가 비어 있는 셀 검증
    chk_adj_codes = consol_validate_codes_present(adj)
    chk_int_codes = consol_validate_codes_present(inter)
    if not chk_adj_codes['ok'] or not chk_int_codes['ok']:
        SIDE_KR = {'debit': '차변', 'credit': '대변'}
        def _fmt_missing(items, sheet_label):
            return [
                {
                    'sheet': it.get('sheet') or sheet_label,
                    'row': it.get('row'),
                    'no': it.get('no'),
                    'side': SIDE_KR.get(it.get('side'), it.get('side')),
                    'amount': it.get('amount'),
                }
                for it in items
            ]
        return jsonify({
            'error': '금액이 입력되어 있는데 코드가 비어 있는 셀이 있어 업로드가 거부되었습니다. '
                     '해당 셀에 계정코드를 입력한 후 다시 업로드하세요.',
            'missing_codes': {
                'adjustment': _fmt_missing(chk_adj_codes['missing'], '연결조정'),
                'intercompany': _fmt_missing(chk_int_codes['missing'], '내부거래'),
            },
        }), 400

    # 저장 직전에는 검증용 보조 필드(_row, _sheet) 제거
    def _strip_aux(items):
        for it in items:
            it.pop('_row', None)
            it.pop('_sheet', None)
    _strip_aux(adj)
    _strip_aux(inter)

    # 종류별 차/대 균형 검증
    bal_adj = consol_validate_balance(adj)
    bal_int = consol_validate_balance(inter)
    if not bal_adj['ok'] or not bal_int['ok']:
        return jsonify({
            'error': '차변과 대변의 합이 일치하지 않아 업로드가 거부되었습니다.',
            'adjustment': {
                'ok': bal_adj['ok'],
                'total_debit': bal_adj['total_debit'],
                'total_credit': bal_adj['total_credit'],
                'diff': bal_adj['diff'],
                'entry_count': bal_adj['entry_count'],
            },
            'intercompany': {
                'ok': bal_int['ok'],
                'total_debit': bal_int['total_debit'],
                'total_credit': bal_int['total_credit'],
                'diff': bal_int['diff'],
                'entry_count': bal_int['entry_count'],
            },
        }), 400

    # 저장: partial 모드면 데이터 있는 시트만 교체, replace는 둘 다 교체
    if mode == 'partial':
        if adj:
            consol_set_journal_partial(group_id, period, 'adjustment', adj, session.get('username') or '')
        if inter:
            consol_set_journal_partial(group_id, period, 'intercompany', inter, session.get('username') or '')
        rec = consol_get_journal(group_id, period) or {}
    else:
        rec = consol_set_journal(group_id, period, adj, inter, session.get('username') or '')

    # 원본 분개 파일 보관 — 동일 그룹/기간의 기존 파일은 확장자와 무관하게 모두 정리 후 새로 저장
    try:
        for old in JOURNAL_DIR.glob(f'{group_id}_{period}.*'):
            try:
                old.unlink()
            except OSError:
                pass
        save_path = JOURNAL_DIR / f'{group_id}_{period}{upload_ext}'
        save_path.write_bytes(raw_bytes)
    except OSError:
        # 파일 시스템 오류로 원본 보관 실패해도 분개 자체는 저장 완료된 상태 → 경고만 로깅
        pass

    return jsonify({
        'ok': True,
        'mode': mode,
        'adjustment_count': len(adj),
        'intercompany_count': len(inter),
        'updated_at': rec.get('updated_at', ''),
    })


def _make_cash_result(ctx, period):
    """주어진 ctx(=`_compute_group_internal` 반환값)로 그룹의 현금정산표를 계산.
    cash_worksheet_compute 의 cf_compute 호출부와 동일한 인자 구성.
    상위 그룹의 rollup 컬럼에 sub의 "연결 최종" CF를 공급하기 위해 사용.
    실패 시 예외를 그대로 전파 — 호출부에서 try/except 처리.
    """
    agg = ctx['agg']
    companies = list((agg or {}).get('companies') or [])
    adj_entries    = ctx.get('adjustment_entries') or []
    inter_entries  = ctx.get('intercompany_entries') or []
    bridge_entries = ctx.get('bridge_entries') or []
    effective_adj = adj_entries + bridge_entries
    group_id = (ctx.get('group') or {}).get('id')

    # 전기(전년 4Q) 내부거래 — 차분 적용
    prior_period = cf_prior_year_4q(period)
    prior_inter_entries = []
    if prior_period and group_id:
        prior_rec = consol_get_journal(group_id, prior_period) or {}
        prior_inter_entries = prior_rec.get('intercompany_entries') or []

    manuals   = _cf_get_manuals(group_id, period)   if group_id else {}
    roundings = _cf_get_roundings(group_id, period) if group_id else {}

    # 자금조정(O 컬럼) — 글로벌세아 전용. 빠뜨리면 최종값이 현금정산표 화면과 달라진다.
    fund_adj = None
    try:
        if (ctx.get('group') or {}).get('name') == '글로벌세아' and group_id:
            fund_adj = _compute_global_sae_fund_adj(group_id, period)
    except Exception:
        fund_adj = None

    # 연결정산표 최종 NI — sub에도 동일 plug 보정 적용 (sub 자체 NI 일치)
    target_final_ni = None
    try:
        for row in (ctx.get('result') or {}).get('rows') or []:
            if str(row.get('code') or '') == '4700004':
                target_final_ni = float(row.get('final') or 0)
                break
    except Exception:
        target_final_ni = None

    return cf_compute(agg, effective_adj, inter_entries, companies,
                      manual_adjustments=manuals,
                      rounding_adjustments=roundings,
                      prior_inter_entries=prior_inter_entries,
                      target_final_ni=target_final_ni,
                      rollups=(ctx.get('rollups') or None),
                      fund_adjustments=fund_adj)


def _bridge_leg(bs_code, bs_name, signed_amt):
    """자동매듭 한 갈래 분개 생성. signed_amt는 4700004(PL 당기순이익) 대비
    BS 자본계정(bs_code)으로 흡수할 부호 있는 금액.
      · signed_amt > 0 → 차변 4700004 / 대변 bs_code  (자본 증가)
      · signed_amt < 0 → 차변 bs_code / 대변 4700004  (자본 감소)
    금액이 미미하면 None.
    """
    a = abs(float(signed_amt or 0))
    if a < 0.5:
        return None
    if signed_amt > 0:
        return {'no': 'AUTO-BRIDGE',
                'debit_code': '4700004', 'debit_name': '당기순이익', 'debit_amt': a,
                'credit_code': bs_code, 'credit_name': bs_name, 'credit_amt': a,
                'memo': f'[자동 매듭] {bs_name} 흡수'}
    return {'no': 'AUTO-BRIDGE',
            'debit_code': bs_code, 'debit_name': bs_name, 'debit_amt': a,
            'credit_code': '4700004', 'credit_name': '당기순이익', 'credit_amt': a,
            'memo': f'[자동 매듭] {bs_name} 흡수'}


def _compute_group_internal(group_id, period, depth=0, _seen=None):
    """그룹 1개를 연결실행. 포함 그룹이 있으면 재귀적으로 먼저 실행해서 rollup 컬럼으로 추가.

    반환: {'result', 'bridge_info', 'bridge_entries', 'entries', 'files',
           'rollups': [{'group_id','name','rows_by_code'}, ...] }
    """
    if depth > 10:
        raise RuntimeError('연결 그룹 중첩 깊이가 너무 큽니다 (>10). 순환 참조 가능성.')
    _seen = set(_seen or [])
    if group_id in _seen:
        raise RuntimeError(f'그룹 순환 참조 감지: {group_id}')
    _seen.add(group_id)

    g = consol_get_group(group_id)
    if not g:
        raise ValueError(f'존재하지 않는 그룹: {group_id}')

    # 1) 직접 회사 매칭 — 해당 기간 멤버였던 회사만 (company_periods의 since/until)
    eff_names = consol_effective_companies(g, period)
    files = _files_for_group(period, eff_names)

    # 1-1) 패키지 미제출 직접 회사도 0값 컬럼으로 표시 (연결정산표에서 누락 방지).
    #      빈 sheets를 가진 합성 extracted를 넣으면 aggregate가 전 계정 0으로 처리한다.
    have_norm = {_norm_co_local(f.get('company', '')) for f in files}
    missing_names = [c for c in eff_names if _norm_co_local(c) not in have_norm]
    if missing_names:
        cur_by_norm = {}
        for m in (_load_company_master().get('companies') or []):
            cur_by_norm[_norm_co_local(m.get('company', ''))] = (m.get('currency') or '').upper()
        for name in missing_names:
            disp = f'{name} (미제출)'   # 진짜 0인 회사와 구분되도록 헤더에 표시
            files.append({
                'company': disp,
                'year': period,
                'missing_package': True,
                'extracted': {
                    'company': disp,
                    'currency': cur_by_norm.get(_norm_co_local(name), '') or '',
                    'sheets': {},
                },
            })

    # 2) 포함 그룹 재귀 실행 → rollup 컬럼 생성
    rollups = []
    for inc_id in (g.get('included_groups') or []):
        inc_g = consol_get_group(inc_id)
        if not inc_g:
            continue
        sub = _compute_group_internal(inc_id, period, depth+1, _seen)
        # detail 행의 최종(P)값만 추출 — 연결정산표 rollup용 (BS/PL 코드)
        rows_by_code = {}
        for row in sub['result']['rows']:
            if row.get('kind') == 'detail' and row.get('code') and row.get('final'):
                rows_by_code[str(row['code'])] = float(row['final'])
        # 현금정산표 rollup용 — sub 그룹의 "연결 현금정산표 최종값"을 추출.
        # 과거에는 sub['agg'] CF 시트의 단순 total(직접 회사 raw 합)을 썼는데,
        # 그러면 sub 그룹의 연결조정/내부거래/수기조정/단수조정/target_final_ni
        # 보정이 전부 빠진 단순 합산값이 올라와 상역 합계가 틀어진다.
        # 대신 sub의 cf_compute 결과(행별 final = 연결 최종)를 사용.
        # 2단계 중첩(글로벌세아 → 상역 → 태림)도 sub의 cf_compute가 이미
        # sub의 rollups를 by_company로 반영하므로 별도 누적 불필요.
        cf_by_code = {}
        try:
            sub_cash = _make_cash_result(sub, period)
        except Exception:
            sub_cash = None

        if sub_cash:
            # 일반 섹션 행 (cf_code → final)
            for sec in (sub_cash.get('sections') or []):
                for crow in (sec.get('rows') or []):
                    ccode = str(crow.get('cf_code') or '').strip()
                    if not ccode:
                        continue
                    cf_by_code[ccode] = float(crow.get('final') or 0)
            # 라벨 행(Ⅴ.환율변동 / Ⅵ.기초현금 / Ⅶ.기말현금)은 cf_sheet 키 형태(LBL::)로
            # 보존해야 상위 그룹에서 매칭된다. sub_cash의 fx_effect/cash_begin/cash_end
            # final을 우선 사용하고, 매칭 안 되면 sub_cf_sheet의 total fallback.
            # 단, '당기순이익' 라벨은 NI 처리에서 final로 채울 것이므로 이 루프에서는 skip.
            sub_cf_sheet = ((sub.get('agg') or {}).get('sheets') or {}).get('CF') or {}
            label_finals = {
                'fx':    float((sub_cash.get('fx_effect') or {}).get('final') or 0),
                'begin': float((sub_cash.get('cash_begin') or {}).get('final') or 0),
                'end':   float((sub_cash.get('cash_end') or {}).get('final') or 0),
            }
            for code, info in sub_cf_sheet.items():
                if not (code and str(code).startswith('LBL::')):
                    continue
                label_text = str(code)[5:]
                if '당기순이익' in label_text:
                    # NI 라벨은 아래 NI 처리에서 final(연결 최종)로 주입 — 여기서 raw로 덮으면 안 됨
                    continue
                if ('환율변동' in label_text) or ('Ⅴ' in label_text):
                    cf_by_code[str(code)] = label_finals['fx']
                elif ('기초의현금' in label_text) or ('기초현금' in label_text) or ('Ⅵ' in label_text):
                    cf_by_code[str(code)] = label_finals['begin']
                elif ('기말의현금' in label_text) or ('기말현금' in label_text) or ('Ⅶ' in label_text):
                    cf_by_code[str(code)] = label_finals['end']
                else:
                    tot = (info or {}).get('total')
                    if tot is None:
                        bc = (info or {}).get('by_company') or {}
                        tot = sum(float(v or 0) for v in bc.values()) if bc else 0
                    try:
                        cf_by_code[str(code)] = float(tot or 0)
                    except (TypeError, ValueError):
                        pass
            # 당기순이익(NI) 행 — sections / LBL 라벨 처리 뒤에 마지막으로 주입.
            # _net_income_v2가 매칭한 cf_code(4900001 / 4700004 / 3500105 / LBL::당기순이익)
            # 그대로 사용해야 상위 그룹의 _net_income_v2가 동일 코드로 픽업한다.
            # 위치 순서: 다른 처리들이 같은 키를 raw 값으로 덮어쓰지 못하도록 맨 마지막.
            ni = sub_cash.get('net_income') or {}
            ni_code = str(ni.get('cf_code') or '').strip()
            if ni_code:
                cf_by_code[ni_code] = float(ni.get('final') or 0)
        else:
            # cf_compute 실패 시 안전 fallback — 기존 raw total 로직
            sub_cf_sheet = ((sub.get('agg') or {}).get('sheets') or {}).get('CF') or {}
            for code, info in sub_cf_sheet.items():
                if not code:
                    continue
                tot = (info or {}).get('total')
                if tot is None:
                    bc = (info or {}).get('by_company') or {}
                    tot = sum(float(v or 0) for v in bc.values()) if bc else 0
                try:
                    cf_by_code[str(code)] = float(tot or 0)
                except (TypeError, ValueError):
                    pass
            for sub_r in (sub.get('rollups') or []):
                for c, v in (sub_r.get('cf_by_code') or {}).items():
                    cf_by_code[c] = cf_by_code.get(c, 0.0) + float(v or 0)

        rollup_name = f'{inc_g["name"]}(연결)'
        rollups.append({
            'group_id': inc_id,
            'name': rollup_name,
            'rows_by_code': rows_by_code,
            'cf_by_code': cf_by_code,
            'sub_result': sub,        # 디버깅/감사용
        })

    # files 에는 미제출 회사(0값 합성)도 포함되므로, 멤버가 하나라도 있으면 0으로라도 계산한다.
    # 진짜 아무 멤버도 없고(포함그룹도 없음) 실행할 게 없을 때만 오류.
    if not files and not rollups:
        raise ValueError(f'{period} 기간에 연결 대상 회사도, 포함 그룹의 결과도 없습니다.')

    # 3) 직접 회사 합산
    def _sort_key(f):
        cur = ((f.get('extracted') or {}).get('currency') or 'ZZZ').upper()
        return (0 if cur == 'KRW' else 1, cur, f.get('company') or '')
    files.sort(key=_sort_key)

    extracted_list = [f['extracted'] for f in files]
    if extracted_list:
        agg = aggregate(extracted_list)
        try:
            agg = _apply_wce_to_aggregation(agg, period)
        except Exception:
            pass
        companies = agg['companies']
    else:
        # 직접 회사가 없고 포함 그룹만 있는 경우 (드문 케이스)
        agg = {'companies': [], 'sheets': {'BS': {}, 'PL_MF': {}}}
        companies = []

    # 4) 분개 (연결조정 + 내부거래) + 자동 매듭
    rec = consol_get_journal(group_id, period) or {}
    adj_entries   = rec.get('adjustment_entries')   or []
    inter_entries = rec.get('intercompany_entries') or []

    # 매듭 분개는 두 종류 통합 기준으로 만들고, '연결조정' 묶음에 추가
    bridge_entries, bridge_info = consol_auto_bridge(adj_entries, inter_entries)

    # 자동매듭을 지배/비지배로 분할:
    #   지배지분순이익 조정분(4900001 최종−합산)만 3500105(당기순이익→이익잉여금)로,
    #   나머지(=비지배지분순이익 조정분)는 3600101(비지배지분)으로 흡수.
    #   비지배지분이 없는 그룹은 나머지=0이라 기존과 동일(전액 3500105).
    imbalance = bridge_info.get('bridge_amount', 0) or 0
    if bridge_info.get('applied') and abs(imbalance) > 0.5:
        pre = (consol_compute_with_rollup(agg, adj_entries, inter_entries, companies, rollups)
               if rollups else consol_compute(agg, adj_entries, inter_entries, companies))
        _pre = {str(r.get('code')): r for r in pre.get('rows', [])}
        _owner = _pre.get('4900001') or {}
        re_portion = (_owner.get('final', 0) or 0) - (_owner.get('sum', 0) or 0)
        nci_portion = imbalance - re_portion
        split = [leg for leg in (
            _bridge_leg('3500105', '당기순이익', re_portion),
            _bridge_leg('3600101', '비지배지분', nci_portion),
        ) if leg]
        if split:
            bridge_entries = split
            bridge_info = {**bridge_info, 'split': True,
                           're_portion': re_portion, 'nci_portion': nci_portion}
    effective_adj = adj_entries + bridge_entries

    # 5) 계산 — rollup이 있으면 컬럼 추가
    if rollups:
        result = consol_compute_with_rollup(agg, effective_adj, inter_entries, companies, rollups)
    else:
        result = consol_compute(agg, effective_adj, inter_entries, companies)

    return {
        'group': g,
        'result': result,
        'bridge_info': bridge_info,
        'bridge_entries': bridge_entries,
        'adjustment_entries': adj_entries,
        'intercompany_entries': inter_entries,
        'files': files,
        'rollups': rollups,
        'agg': agg,
    }


@app.route('/consolidation/dashboard')
@login_required
@require_permission('consol.compute')
def consolidation_dashboard_index():
    """그룹별 대시보드 메인. 그룹/기간 선택 후 차트·지표 표시."""
    year = request.args.get('year') or YEARS_DATA.get('default')
    if not _valid_year(year):
        year = YEARS_DATA.get('default')
    group_id = request.args.get('group') or ''
    return render_template('consolidation_dashboard.html',
                           year=year, years=YEARS_DATA['years'],
                           group_id=group_id,
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


def _build_dashboard_payload(ctx, period):
    """단일 ctx로부터 대시보드 데이터 dict를 빌드. 포함 그룹(rollup) 재귀 렌더링에 사용됨."""
    g = ctx['group']
    result = ctx['result']
    rows_by_code = {str(r['code']): r for r in result['rows'] if r.get('code')}

    def _row(code):
        r = rows_by_code.get(code) or {}
        return {
            'code': code,
            'name': r.get('name', ''),
            'sum': r.get('sum', 0) or 0,
            'dr_adj': r.get('dr_adj', 0) or 0,
            'cr_adj': r.get('cr_adj', 0) or 0,
            'dr_int': r.get('dr_int', 0) or 0,
            'cr_int': r.get('cr_int', 0) or 0,
            'final': r.get('final', 0) or 0,
        }

    # 핵심 지표
    bs_assets   = _row('1000000')
    bs_liab     = _row('2000000')
    bs_equity   = _row('3000000')
    pl_sales    = _row('4100000')
    pl_cogs     = _row('4200000')
    pl_gross    = _row('4700001')
    pl_op       = _row('4700002')
    pl_pretax   = _row('4700003')
    pl_ni       = _row('4700004')
    pl_ni_owner = _row('4900001')
    pl_ni_nci   = _row('4900002')

    # ─── 차입금 (총차입금 / 외부차입금 / 내부차입금) ─────────────────
    # 메인페이지 합산 대시보드와 동일한 BS 차입금 코드들
    DEBT_CODES = ['2100201', '2100202', '2100203', '2100204', '2100205',
                  '2100301', '2100391', '2200101', '2200201', '2200291']

    # 총차입금: rows_by_code의 sum / final 합산
    debt_total_sum   = sum(_row(c)['sum']   for c in DEBT_CODES)
    debt_total_final = sum(_row(c)['final'] for c in DEBT_CODES)

    # 외부차입금: 직접 회사별로 (BS 차입금 - CF2/CF3 기말) 합산 + 포함 그룹은 이미 연결완료된 BS 차입금
    agg_for_debt = ctx.get('agg') or {}
    bs_for_debt  = (agg_for_debt.get('sheets') or {}).get('BS')        or {}
    cf2_for_debt = (agg_for_debt.get('sheets') or {}).get('CF2_연결') or {}
    cf3_for_debt = (agg_for_debt.get('sheets') or {}).get('CF3_연결') or {}
    direct_companies = agg_for_debt.get('companies') or []

    external_total = 0.0
    for co in direct_companies:
        co_debt = 0.0
        for dc in DEBT_CODES:
            co_debt += (bs_for_debt.get(dc, {}).get('by_company', {}) or {}).get(co, 0) or 0
        co_internal = 0.0
        for conn_sheet in (cf2_for_debt, cf3_for_debt):
            for key, info in conn_sheet.items():
                label = key.split('::', 1)[1] if '::' in key else ''
                if '기말' in label:
                    co_internal += (info.get('by_company', {}) or {}).get(co, 0) or 0
        # 캡 처리: 내부차입금이 총차입금을 초과할 수 없음 (소스 파일 오차 보정)
        if co_internal > co_debt:
            co_internal = co_debt
        external_total += (co_debt - co_internal)

    # 포함 그룹(rollup): 이미 연결완료된 BS 차입금은 전부 외부차입금으로 간주
    for r in (ctx.get('rollups') or []):
        rollup_name = r['name']
        for dc in DEBT_CODES:
            external_total += (rows_by_code.get(dc, {}).get('companies', {}) or {}).get(rollup_name, 0) or 0

    # 은행차입금은 연결조정으로 변동되지 않음 (외부 채권자 대상이므로) → sum == final
    external_sum   = external_total
    external_final = external_total

    bs_debt_total = {'code': '차입금총계', 'name': '차입금총계',
                     'sum': debt_total_sum, 'final': debt_total_final,
                     'dr_adj': 0, 'cr_adj': 0, 'dr_int': 0, 'cr_int': 0}
    bs_debt_bank = {'code': '은행차입금', 'name': '은행차입금',
                    'sum': external_sum, 'final': external_final,
                    'dr_adj': 0, 'cr_adj': 0, 'dr_int': 0, 'cr_int': 0}

    # 회사별 통화 매핑 (그룹화에 사용)
    company_currency = {}
    for fr in (ctx['files'] or []):
        co = (fr.get('company') or '').strip()
        cur = ((fr.get('extracted') or {}).get('currency') or '').upper()
        if co:
            company_currency[co] = cur or 'KRW'

    rollup_names = {r['name'] for r in (ctx['rollups'] or [])}
    group_name = g.get('name', '')

    # 회사별 자산총계 / 매출액 (rollup 컬럼 포함)
    def _by_company(code):
        r = rows_by_code.get(code) or {}
        by_co = r.get('companies') or {}
        return [{'company': c, 'value': by_co.get(c, 0) or 0,
                 'currency': company_currency.get(c, '' if c in rollup_names else 'KRW'),
                 'is_rollup': c in rollup_names}
                for c in result['companies']]

    # 각 rollup이 해외 전용 그룹인지 판정 (소속 회사 통화가 전부 KRW가 아닐 때 → 해외)
    def _is_overseas_rollup(rollup_ctx):
        sub_files = (rollup_ctx.get('sub_result') or {}).get('files') or []
        if not sub_files:
            return False
        krw = 0
        non_krw = 0
        for f in sub_files:
            cur = ((f.get('extracted') or {}).get('currency') or '').upper()
            if cur == 'KRW' or not cur:
                krw += 1
            else:
                non_krw += 1
        return krw == 0 and non_krw > 0

    overseas_rollup_names = set()
    for r in (ctx['rollups'] or []):
        if _is_overseas_rollup(r):
            overseas_rollup_names.add(r['name'])

    # ── 대시보드 가상 합산 그룹 ──
    # 회사명에 패턴이 포함되면 해당 가상 그룹 버킷으로 묶음 (대시보드 표시 전용)
    VIRTUAL_BUCKETS = [
        {
            'name': 'Tegra(합산)',
            'patterns': ['Tegra', 'Southern Apparel', 'Decotex'],   # case-insensitive contains
            'type': 'virtual',
        },
    ]

    def _match_virtual_bucket(company_name):
        if not company_name:
            return None
        co_lower = company_name.lower()
        for vb in VIRTUAL_BUCKETS:
            for p in vb['patterns']:
                if p.lower() in co_lower:
                    return vb
        return None

    def _bucketize(per_company):
        """버킷: 본사(개별) / 실제 포함그룹 / 가상 합산(Tegra) / 기타 국내법인 / 기타 해외법인."""
        main_val = 0
        main_label = None
        rollup_buckets = []
        virtual_acc = {}   # 가상 그룹명 → {'value','count'}
        domestic_val = 0
        domestic_count = 0
        overseas_val = 0
        overseas_count = 0

        # 1) 실제 rollup 처리
        for r in (ctx['rollups'] or []):
            v = next((x['value'] for x in per_company if x['company'] == r['name']), 0)
            if r['name'] in overseas_rollup_names:
                overseas_val += v
                overseas_count += len((r.get('sub_result') or {}).get('files') or [])
            else:
                rollup_buckets.append({'label': r['name'], 'value': v, 'type': 'rollup'})

        # 2) 직접 회사 처리
        for x in per_company:
            co = x['company']
            v = x['value']
            if co in rollup_names:
                continue
            # 본사 탐지
            # 1) 완전 일치 (회사명 == 그룹명)
            # 2) "(개별)" 떼면 그룹명과 같음
            # 3) "(개별)" 버전이면서, "(개별)" 떼고 비교했을 때 그룹명이 회사명의 prefix 또는 suffix
            #    예: 상역 그룹 + "세아상역(개별)" → "세아상역".endswith("상역") = True → 본사 ✓
            #    예: 태림 그룹 + "㈜전주원파워(개별)" → "전주원파워"는 "태림"으로 시작·끝 안 함 → 본사 X
            #    "(개별)" 없는 단순 부분일치는 본사로 인정하지 않음 (예: 태림 그룹의 "태림판지"는 본사 X)
            co_stripped = co.replace('(개별)', '').strip().lstrip('㈜').strip()
            is_main = bool(group_name) and (
                co == group_name
                or co_stripped == group_name
                or (
                    '(개별)' in co
                    and (co_stripped.endswith(group_name) or co_stripped.startswith(group_name))
                )
            )
            if is_main and main_label is None:
                main_label = co
                main_val = v
                continue
            # 가상 합산 버킷
            vb = _match_virtual_bucket(co)
            if vb is not None:
                slot = virtual_acc.setdefault(vb['name'], {'value': 0, 'count': 0})
                slot['value'] += v
                slot['count'] += 1
                continue
            # 통화별
            cur = company_currency.get(co, 'KRW')
            if cur and cur != 'KRW':
                overseas_val += v
                overseas_count += 1
            else:
                domestic_val += v
                domestic_count += 1

        out = []
        if main_label is not None:
            out.append({'label': main_label, 'value': main_val, 'type': 'main'})
        out.extend(rollup_buckets)
        for vname, slot in virtual_acc.items():
            out.append({'label': vname, 'value': slot['value'],
                        'type': 'virtual', 'count': slot['count']})
        if domestic_count > 0:
            out.append({'label': f'기타 국내법인 ({domestic_count}개사)',
                        'value': domestic_val, 'type': 'domestic', 'count': domestic_count})
        if overseas_count > 0:
            out.append({'label': '기타 해외법인',
                        'value': overseas_val, 'type': 'overseas', 'count': overseas_count})
        return out

    # 검증행
    check_row = next((r for r in result['rows'] if r.get('kind') == 'check'), None)
    check_val = (check_row or {}).get('final', 0)

    # 비율 계산
    def _safe_div(a, b):
        return (a / b) if b else 0

    metrics = {
        'debt_ratio_sum': _safe_div(bs_liab['sum'], bs_equity['sum']),
        'debt_ratio_final': _safe_div(bs_liab['final'], bs_equity['final']),
        'op_margin_sum': _safe_div(pl_op['sum'], pl_sales['sum']),
        'op_margin_final': _safe_div(pl_op['final'], pl_sales['final']),
        'net_margin_sum': _safe_div(pl_ni['sum'], pl_sales['sum']),
        'net_margin_final': _safe_div(pl_ni['final'], pl_sales['final']),
    }

    # ─── 전년 연결값 (수기 입력) 주입: 각 KPI에 compare 필드 추가 ─────────
    prior_rec = consol_get_prior(g.get('id') or '')
    py = prior_year_of(period)
    pp = prior_period_of(period)
    prior_bs = (prior_rec.get('bs_by_year') or {}).get(py or '', {}) or {}
    prior_pl = (prior_rec.get('pl_by_period') or {}).get(pp or '', {}) or {}

    def _set_compare(kpi_dict, label, src):
        v = src.get(label)
        kpi_dict['compare'] = v if v is not None else None

    _set_compare(bs_assets,     '자산총계', prior_bs)
    _set_compare(bs_liab,       '부채총계', prior_bs)
    _set_compare(bs_equity,     '자본총계', prior_bs)
    _set_compare(bs_debt_total, '차입금총계', prior_bs)
    _set_compare(bs_debt_bank,  '은행차입금', prior_bs)
    _set_compare(pl_sales, '매출액',     prior_pl)
    _set_compare(pl_op,    '영업이익',   prior_pl)
    _set_compare(pl_ni,    '당기순이익', prior_pl)
    # 표시되지 않거나 전년 입력 항목 없음 → compare = None
    for x in (pl_cogs, pl_gross, pl_pretax, pl_ni_owner, pl_ni_nci):
        x['compare'] = None

    # 전년 기반 비율 (입력값이 모두 있을 때만)
    prior_bs_liab   = prior_bs.get('부채총계')
    prior_bs_equity = prior_bs.get('자본총계')
    prior_pl_sales  = prior_pl.get('매출액')
    prior_pl_op     = prior_pl.get('영업이익')
    prior_pl_ni     = prior_pl.get('당기순이익')
    metrics['debt_ratio_compare'] = (_safe_div(prior_bs_liab, prior_bs_equity)
                                     if prior_bs_liab is not None and prior_bs_equity else None)
    metrics['op_margin_compare']  = (_safe_div(prior_pl_op, prior_pl_sales)
                                     if prior_pl_op is not None and prior_pl_sales else None)
    metrics['net_margin_compare'] = (_safe_div(prior_pl_ni, prior_pl_sales)
                                     if prior_pl_ni is not None and prior_pl_sales else None)

    # 주요 자산 구성 (유동자산, 비유동자산)
    asset_breakdown = [
        {'name': '유동자산', 'sum': _row('1100000')['sum'], 'final': _row('1100000')['final']},
        {'name': '비유동자산', 'sum': _row('1200000')['sum'], 'final': _row('1200000')['final']},
    ]
    liab_breakdown = [
        {'name': '유동부채', 'sum': _row('2100000')['sum'], 'final': _row('2100000')['final']},
        {'name': '비유동부채', 'sum': _row('2200000')['sum'], 'final': _row('2200000')['final']},
    ]
    equity_breakdown = [
        {'name': '자본금', 'sum': _row('3100000')['sum'], 'final': _row('3100000')['final']},
        {'name': '자본잉여금', 'sum': _row('3200000')['sum'], 'final': _row('3200000')['final']},
        {'name': '자본조정', 'sum': _row('3300000')['sum'], 'final': _row('3300000')['final']},
        {'name': '기타포괄손익누계', 'sum': _row('3400000')['sum'], 'final': _row('3400000')['final']},
        {'name': '이익잉여금', 'sum': _row('3500000')['sum'], 'final': _row('3500000')['final']},
        {'name': '비지배지분', 'sum': _row('3600101')['sum'], 'final': _row('3600101')['final']},
    ]

    return {
        'ok': True,
        'group': g,
        'period': period,
        'prior_year': py,
        'prior_period': pp,
        'companies': result['companies'],
        'rollups': [
            {'group_id': r['group_id'], 'name': r['name'],
             'group_name': r['sub_result']['group']['name']}
            for r in ctx['rollups']
        ],
        'matched_files_count': len(ctx['files']),
        'adjustment_count': len(ctx['adjustment_entries']),
        'intercompany_count': len(ctx['intercompany_entries']),
        'bridge': {
            'applied': ctx['bridge_info']['applied'],
            'amount': ctx['bridge_info']['bridge_amount'],
        },
        'check_imbalance': check_val,
        'kpi': {
            'bs_assets': bs_assets,
            'bs_liab':   bs_liab,
            'bs_equity': bs_equity,
            'bs_debt_total':    bs_debt_total,
            'bs_debt_bank':     bs_debt_bank,
            'pl_sales':  pl_sales,
            'pl_cogs':   pl_cogs,
            'pl_gross':  pl_gross,
            'pl_op':     pl_op,
            'pl_pretax': pl_pretax,
            'pl_ni':     pl_ni,
            'pl_ni_owner': pl_ni_owner,
            'pl_ni_nci':   pl_ni_nci,
        },
        'metrics': metrics,
        'breakdown': {
            'asset': asset_breakdown,
            'liab':  liab_breakdown,
            'equity': equity_breakdown,
        },
        'by_company': {
            'assets':  _by_company('1000000'),
            'sales':   _by_company('4100000'),
            'op':      _by_company('4700002'),
            'ni':      _by_company('4700004'),
        },
        'by_company_grouped': {
            'assets':  _bucketize(_by_company('1000000')),
            'sales':   _bucketize(_by_company('4100000')),
            'op':      _bucketize(_by_company('4700002')),
            'ni':      _bucketize(_by_company('4700004')),
        },
    }


@app.route('/consolidation/dashboard/<group_id>/data')
@login_required
@require_permission('consol.compute')
def consolidation_dashboard_data(group_id):
    """대시보드용 핵심 지표/차트 데이터. 포함 그룹(rollup)은 동일 구성의 sub_dashboards로 함께 반환."""
    period = (request.args.get('period') or YEARS_DATA.get('default') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 기간'}), 400
    g = consol_get_group(group_id)
    if not g:
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    blocked = _unclosed_json(period)
    if blocked:
        return blocked

    try:
        ctx = _compute_group_internal(group_id, period)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400

    payload = _build_dashboard_payload(ctx, period)
    payload['provisional'] = not _is_locked(period)

    # 포함 그룹(rollup) 각각의 페이로드를 빌드 → 그 그룹의 by_company_grouped 슬라이스로
    # 메인 도넛의 단일 rollup 슬라이스를 펼쳐 치환한다.
    sub_payload_by_label = {}    # 예: '상역(연결)' → 상역 그룹 자체의 payload
    for r in (ctx.get('rollups') or []):
        sub_ctx = r.get('sub_result')
        if not sub_ctx:
            continue
        try:
            sub_payload_by_label[r['name']] = _build_dashboard_payload(sub_ctx, period)
        except Exception:
            pass

    def _expand_rollups(buckets, metric_key):
        """rollup 슬라이스를 그 그룹의 by_company_grouped[metric_key] 슬라이스로 치환."""
        out = []
        for bk in buckets:
            if bk.get('type') == 'rollup' and bk.get('label') in sub_payload_by_label:
                sub_p = sub_payload_by_label[bk['label']]
                sub_buckets = (sub_p.get('by_company_grouped') or {}).get(metric_key) or []
                if sub_buckets:
                    out.extend(sub_buckets)
                    continue
            out.append(bk)
        return out

    grouped = payload.get('by_company_grouped') or {}
    payload['by_company_grouped'] = {
        'assets': _expand_rollups(grouped.get('assets') or [], 'assets'),
        'sales':  _expand_rollups(grouped.get('sales')  or [], 'sales'),
        'op':     _expand_rollups(grouped.get('op')     or [], 'op'),
        'ni':     _expand_rollups(grouped.get('ni')     or [], 'ni'),
    }
    return jsonify(payload)


# ─── 대시보드 엑셀 다운로드 ──────────────────────────────────────────────────
def _build_dashboard_excel(payload: dict) -> bytes:
    """대시보드 payload → 시각화된 엑셀 워크북 (KPI 카드 + 도넛/막대 차트)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import DoughnutChart, BarChart, Reference
    from openpyxl.chart.label import DataLabelList

    EOK = 1e8  # 억원 단위 변환 (대시보드 화면과 동일)
    NUM = '#,##0;(#,##0);"-"'              # 원 단위 (정밀)
    NUM_EOK = '#,##0"억";(#,##0)"억";"-"'   # 억원 표시
    PCT = '0.00%;(0.00%);"-"'

    # 색 팔레트 — 대시보드와 톤 맞춤
    C_BRAND = '1F3864'
    C_BRAND_LIGHT = 'D9E1F2'
    C_BG_CARD = 'F4F6FA'
    C_ACCENT_BLUE = '4472C4'
    C_ACCENT_GREEN = '70AD47'
    C_ACCENT_ORANGE = 'ED7D31'
    C_ACCENT_RED = 'C0504D'
    C_TEXT_MUTED = '6B7280'

    HDR_FILL = PatternFill('solid', start_color=C_BRAND)
    HDR_FONT = Font(bold=True, color='FFFFFF', name='맑은 고딕', size=11)
    SUB_FILL = PatternFill('solid', start_color=C_BRAND_LIGHT)
    SUB_FONT = Font(bold=True, color=C_BRAND, name='맑은 고딕', size=11)
    DATA_FONT = Font(name='맑은 고딕', size=10)
    TITLE_FONT = Font(bold=True, color=C_BRAND, size=18, name='맑은 고딕')
    SUBTITLE_FONT = Font(color=C_TEXT_MUTED, size=10, italic=True, name='맑은 고딕')
    THIN = Side(border_style='thin', color='BFBFBF')
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    wb = Workbook()

    def _style_header_row(ws, row, cols, start_col=1):
        for c in range(start_col, start_col + cols):
            cell = ws.cell(row, c)
            cell.font = HDR_FONT
            cell.fill = HDR_FILL
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = BORDER

    def _style_data_cell(cell, fmt=None, align=None):
        cell.font = DATA_FONT
        cell.border = BORDER
        if fmt:
            cell.number_format = fmt
        if align:
            cell.alignment = align

    def _put_title(ws, title, subtitle, span_cols):
        ws.row_dimensions[1].height = 30
        ws.row_dimensions[2].height = 18
        ws['A1'] = title
        ws['A1'].font = TITLE_FONT
        ws['A1'].alignment = Alignment(vertical='center')
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span_cols)
        ws['A2'] = subtitle
        ws['A2'].font = SUBTITLE_FONT
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span_cols)

    def _kpi_card(ws, row, col, span, label, value_eok, compare_eok=None,
                  accent=C_ACCENT_BLUE):
        """KPI 카드 — 3행 × span 열 머지 블록.
          row+0  라벨   (배경 accent, 흰글씨, 좌측 정렬)
          row+1  값(억) (흰배경, 큰 글씨, 우측 정렬)
          row+2  전년대비 변화 (작은 글씨)
        """
        # 라벨 행
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
        lc = ws.cell(row, col, label)
        lc.font = Font(bold=True, color='FFFFFF', name='맑은 고딕', size=10)
        lc.fill = PatternFill('solid', start_color=accent)
        lc.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        lc.border = BORDER
        for cc in range(col + 1, col + span):
            ws.cell(row, cc).fill = PatternFill('solid', start_color=accent)
            ws.cell(row, cc).border = BORDER

        # 값 행
        ws.merge_cells(start_row=row + 1, start_column=col,
                       end_row=row + 1, end_column=col + span - 1)
        vc = ws.cell(row + 1, col, value_eok)
        vc.font = Font(bold=True, color=C_BRAND, name='맑은 고딕', size=18)
        vc.fill = PatternFill('solid', start_color=C_BG_CARD)
        vc.alignment = Alignment(horizontal='right', vertical='center', indent=2)
        vc.number_format = NUM_EOK
        vc.border = BORDER
        for cc in range(col + 1, col + span):
            ws.cell(row + 1, cc).fill = PatternFill('solid', start_color=C_BG_CARD)
            ws.cell(row + 1, cc).border = BORDER

        # 변화 행
        ws.merge_cells(start_row=row + 2, start_column=col,
                       end_row=row + 2, end_column=col + span - 1)
        if compare_eok is None or compare_eok == 0:
            txt = ' '
            color = C_TEXT_MUTED
        else:
            diff = value_eok - compare_eok
            pct = (diff / compare_eok) if compare_eok else 0
            arrow = '▲' if diff >= 0 else '▼'
            color = C_ACCENT_GREEN if diff >= 0 else C_ACCENT_RED
            txt = f'전년 {compare_eok:,.0f}억  {arrow} {abs(pct)*100:.1f}%'
        cc = ws.cell(row + 2, col, txt)
        cc.font = Font(color=color, name='맑은 고딕', size=9)
        cc.fill = PatternFill('solid', start_color=C_BG_CARD)
        cc.alignment = Alignment(horizontal='right', vertical='center', indent=2)
        cc.border = BORDER
        for cc2 in range(col + 1, col + span):
            ws.cell(row + 2, cc2).fill = PatternFill('solid', start_color=C_BG_CARD)
            ws.cell(row + 2, cc2).border = BORDER

        ws.row_dimensions[row].height = 22
        ws.row_dimensions[row + 1].height = 34
        ws.row_dimensions[row + 2].height = 18

    g = payload.get('group') or {}
    period = payload.get('period') or ''
    kpi = payload.get('kpi') or {}

    def _eok(d, key='final'):
        if not d: return 0
        v = d.get(key, 0) or 0
        return v / EOK

    # ─────────────────────────────────────────────────────────────
    # 시트 1: 개요 — KPI 카드 그리드 (대시보드 메인 화면 미러)
    # ─────────────────────────────────────────────────────────────
    ws = wb.active
    ws.title = '개요'
    _put_title(ws,
        f'연결 대시보드 — {g.get("name", "")} / {period}',
        f'단위: 억원  ·  최종(연결조정+내부거래 반영)  ·  전년 대비 변동 표시',
        span_cols=9)

    # 4컬럼 × 카드 그리드 (각 카드 = 2컬럼 폭)
    # 1줄: 자산 / 부채 / 자본 / 차입금
    # 2줄: 매출 / 영업이익 / 순이익 / 은행차입금
    card_grid = [
        # (행, 시작컬럼, label, kpi_dict, accent)
        (4,  1, '자산총계',   kpi.get('bs_assets'),     C_ACCENT_BLUE),
        (4,  3, '부채총계',   kpi.get('bs_liab'),       C_ACCENT_ORANGE),
        (4,  5, '자본총계',   kpi.get('bs_equity'),     C_ACCENT_GREEN),
        (4,  7, '차입금총계', kpi.get('bs_debt_total'), C_ACCENT_RED),
        (8,  1, '매출액',     kpi.get('pl_sales'),      C_ACCENT_BLUE),
        (8,  3, '영업이익',   kpi.get('pl_op'),         C_ACCENT_GREEN),
        (8,  5, '당기순이익', kpi.get('pl_ni'),         C_ACCENT_GREEN),
        (8,  7, '은행차입금', kpi.get('bs_debt_bank'),  C_ACCENT_ORANGE),
    ]
    for row, col, lbl, d, ac in card_grid:
        comp = (d or {}).get('compare')
        comp_eok = (comp / EOK) if comp is not None else None
        _kpi_card(ws, row, col, span=2, label=lbl,
                  value_eok=_eok(d), compare_eok=comp_eok, accent=ac)

    # 카드 그리드 컬럼 폭
    for c in range(1, 10):
        ws.column_dimensions[get_column_letter(c)].width = 13

    # 그룹 메타 정보 표
    r0 = 13
    ws.cell(r0, 1, '그룹 정보').font = SUB_FONT
    ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=4)
    ws.cell(r0, 1).fill = SUB_FILL
    r0 += 1
    meta_rows = [
        ('당기 기간',     period),
        ('비교 전년',     payload.get('prior_year') or '-'),
        ('매칭 파일 수', payload.get('matched_files_count', 0)),
        ('연결조정 분개', payload.get('adjustment_count', 0)),
        ('내부거래 분개', payload.get('intercompany_count', 0)),
        ('자동매듭 적용', 'YES' if (payload.get('bridge') or {}).get('applied') else 'NO'),
        ('자동매듭 금액', (payload.get('bridge') or {}).get('amount', 0) or 0),
        ('검증 차이 (final)', payload.get('check_imbalance', 0) or 0),
    ]
    for i, (k, v) in enumerate(meta_rows):
        ws.cell(r0 + i, 1, k)
        ws.cell(r0 + i, 1).font = Font(bold=True, name='맑은 고딕', size=10, color=C_BRAND)
        ws.cell(r0 + i, 1).fill = SUB_FILL
        ws.cell(r0 + i, 1).border = BORDER
        c2 = ws.cell(r0 + i, 2, v)
        _style_data_cell(c2,
            NUM if isinstance(v, (int, float)) and not isinstance(v, bool) else None)
        c2.alignment = Alignment(
            horizontal='right' if isinstance(v, (int, float)) and not isinstance(v, bool) else 'left',
            vertical='center')

    # ─────────────────────────────────────────────────────────────
    # 시트 2: 회사별 구성 — 4개 도넛 차트 (대시보드의 도넛과 동일 데이터)
    # ─────────────────────────────────────────────────────────────
    ws = wb.create_sheet('회사별 구성')
    _put_title(ws, '회사별 구성', '대시보드 도넛 차트 — 버킷 기준(본사·포함그룹·해외 등)', span_cols=6)

    bcg = payload.get('by_company_grouped') or {}
    # 메트릭별로 버킷 라벨 union 정렬
    METRICS = [
        ('assets', '자산총계'),
        ('sales',  '매출액'),
        ('op',     '영업이익'),
        ('ni',     '당기순이익'),
    ]

    # 데이터 표 + 차트 — 메트릭 블록을 22행 간격으로 세로 배치 (차트 높이 9cm ≈ 18행 + 여유)
    chart_anchors = ['F4', 'F26', 'F48', 'F70']
    block_start_row = 4
    for idx, (key, label) in enumerate(METRICS):
        buckets = [b for b in (bcg.get(key) or []) if (b.get('value') or 0) != 0]
        if not buckets:
            continue

        r = block_start_row + idx * 22
        # 섹션 헤더
        ws.cell(r, 1, label).font = SUB_FONT
        ws.cell(r, 1).fill = SUB_FILL
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)

        ws.cell(r + 1, 1, '버킷');  ws.cell(r + 1, 2, '구분');
        ws.cell(r + 1, 3, '값(원)'); ws.cell(r + 1, 4, '값(억)')
        _style_header_row(ws, r + 1, 4)

        data_start = r + 2
        for i, b in enumerate(buckets):
            rr = data_start + i
            ws.cell(rr, 1, b.get('label') or '')
            ws.cell(rr, 2, b.get('type') or '')
            v = b.get('value', 0) or 0
            ws.cell(rr, 3, v)
            ws.cell(rr, 4, v / EOK)
            for c in range(1, 5):
                _style_data_cell(ws.cell(rr, c), NUM if c == 3 else (NUM_EOK if c == 4 else None))
        data_end = data_start + len(buckets) - 1

        # 도넛 차트
        chart = DoughnutChart()
        chart.title = label
        chart.style = 26
        chart.holeSize = 55
        labels_ref = Reference(ws, min_col=1, min_row=data_start, max_row=data_end)
        # 음수가 섞이면 도넛에 부적합 → 절댓값 컬럼(E열) 추가해서 차트에만 사용
        if any((ws.cell(rr, 3).value or 0) < 0 for rr in range(data_start, data_end + 1)):
            ws.cell(r + 1, 5, '|값|').font = HDR_FONT
            ws.cell(r + 1, 5).fill = HDR_FILL
            ws.cell(r + 1, 5).alignment = Alignment(horizontal='center')
            for rr in range(data_start, data_end + 1):
                ws.cell(rr, 5, abs(ws.cell(rr, 3).value or 0))
                _style_data_cell(ws.cell(rr, 5), NUM)
            data_ref = Reference(ws, min_col=5, min_row=data_start, max_row=data_end)
        else:
            data_ref = Reference(ws, min_col=3, min_row=data_start, max_row=data_end)
        chart.add_data(data_ref, titles_from_data=False)
        chart.set_categories(labels_ref)
        # 라벨 — 퍼센트만, 슬라이스 밖에 표시. 값/계열명/카테고리 모두 끔(범례에 카테고리가 이미 있음).
        chart.dataLabels = DataLabelList(
            showVal=False,
            showCatName=False,
            showSerName=False,
            showPercent=True,
            showLegendKey=False,
            showBubbleSize=False,
        )
        chart.height = 9.0
        chart.width = 14.0
        ws.add_chart(chart, chart_anchors[idx])

    for c, w in enumerate([22, 16, 18, 14, 14, 14], 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────
    # 시트 3: 자산·부채·자본 구성 — 막대 차트 3개
    # ─────────────────────────────────────────────────────────────
    ws = wb.create_sheet('자산·부채·자본')
    _put_title(ws, '자산 · 부채 · 자본 구성', '합산 vs 최종 비교 (단위: 억원)', span_cols=6)

    bd = payload.get('breakdown') or {}
    bd_blocks = [
        ('asset',  '자산 구성',  C_ACCENT_BLUE),
        ('liab',   '부채 구성',  C_ACCENT_ORANGE),
        ('equity', '자본 구성',  C_ACCENT_GREEN),
    ]

    row_anchor = 4
    bar_anchors = ['F4', 'F26', 'F48']
    for idx, (key, label, color) in enumerate(bd_blocks):
        items = bd.get(key) or []
        if not items:
            continue

        r = row_anchor + idx * 22
        ws.cell(r, 1, label).font = SUB_FONT
        ws.cell(r, 1).fill = SUB_FILL
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)

        ws.cell(r + 1, 1, '항목'); ws.cell(r + 1, 2, '합산(억)'); ws.cell(r + 1, 3, '최종(억)')
        _style_header_row(ws, r + 1, 3)

        data_start = r + 2
        for i, it in enumerate(items):
            rr = data_start + i
            ws.cell(rr, 1, it.get('name') or '')
            ws.cell(rr, 2, (it.get('sum')   or 0) / EOK)
            ws.cell(rr, 3, (it.get('final') or 0) / EOK)
            _style_data_cell(ws.cell(rr, 1))
            _style_data_cell(ws.cell(rr, 2), NUM_EOK)
            _style_data_cell(ws.cell(rr, 3), NUM_EOK)
        data_end = data_start + len(items) - 1

        chart = BarChart()
        chart.type = 'col'        # 세로 막대 (가로 막대는 카테고리 라벨이 회전돼 안 보임)
        chart.style = 11
        chart.title = label
        chart.y_axis.title = None
        chart.x_axis.title = None
        chart.y_axis.number_format = '#,##0"억"'
        data = Reference(ws, min_col=2, max_col=3, min_row=r + 1, max_row=data_end)
        cats = Reference(ws, min_col=1, min_row=data_start, max_row=data_end)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        # 막대 위에 값 표시 — 억 단위
        chart.dataLabels = DataLabelList(
            showVal=True,
            showCatName=False,
            showSerName=False,
            showPercent=False,
            showLegendKey=False,
        )
        chart.dataLabels.numFmt = '#,##0"억"'
        chart.height = 9.0
        chart.width = 14.0
        ws.add_chart(chart, bar_anchors[idx])

    for c, w in enumerate([22, 16, 16, 12, 12, 14], 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # ─────────────────────────────────────────────────────────────
    # 시트 4: 재무비율 — 막대 차트
    # ─────────────────────────────────────────────────────────────
    ws = wb.create_sheet('재무비율')
    _put_title(ws, '주요 재무비율', '합산 / 최종 / 전년 비교', span_cols=6)

    for i, h in enumerate(['지표', '합산 기준', '최종 기준', '전년'], 1):
        ws.cell(4, i, h)
    _style_header_row(ws, 4, 4)
    m = payload.get('metrics') or {}
    ratio_rows = [
        ('부채비율',   m.get('debt_ratio_sum'),  m.get('debt_ratio_final'),  m.get('debt_ratio_compare')),
        ('영업이익률', m.get('op_margin_sum'),   m.get('op_margin_final'),   m.get('op_margin_compare')),
        ('순이익률',   m.get('net_margin_sum'),  m.get('net_margin_final'),  m.get('net_margin_compare')),
    ]
    for i, (label, s, f, c) in enumerate(ratio_rows, start=5):
        ws.cell(i, 1, label)
        ws.cell(i, 2, s)
        ws.cell(i, 3, f)
        ws.cell(i, 4, c)
        for col in range(1, 5):
            _style_data_cell(ws.cell(i, col), PCT if col > 1 else None)
    for c, w in enumerate([18, 16, 16, 16, 4, 16], 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    chart = BarChart()
    chart.type = 'col'
    chart.style = 11
    chart.title = '재무비율'
    data = Reference(ws, min_col=2, max_col=4, min_row=4, max_row=7)
    cats = Reference(ws, min_col=1, min_row=5, max_row=7)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 9
    chart.width = 14
    chart.y_axis.number_format = PCT
    chart.dataLabels = DataLabelList(
        showVal=True,
        showCatName=False,
        showSerName=False,
        showPercent=False,
        showLegendKey=False,
    )
    chart.dataLabels.numFmt = PCT
    ws.add_chart(chart, 'F4')

    # ─────────────────────────────────────────────────────────────
    # 시트 5: KPI 상세 — 분개 효과까지 전 항목 (테이블)
    # ─────────────────────────────────────────────────────────────
    ws = wb.create_sheet('KPI 상세')
    _put_title(ws, 'KPI 상세 — 분개 효과 포함', '합산 → 연결조정/내부거래 차·대 → 최종 → 전년', span_cols=10)

    KPI_HEADERS = ['구분', '항목', '코드',
                   '합산', '연결조정(차)', '연결조정(대)',
                   '내부거래(차)', '내부거래(대)',
                   '최종', '전년']
    for i, h in enumerate(KPI_HEADERS, 1):
        ws.cell(4, i, h)
    _style_header_row(ws, 4, len(KPI_HEADERS))

    BS_ROWS = [('재무상태표', '자산총계', kpi.get('bs_assets')),
               ('재무상태표', '부채총계', kpi.get('bs_liab')),
               ('재무상태표', '자본총계', kpi.get('bs_equity')),
               ('재무상태표', '차입금총계', kpi.get('bs_debt_total')),
               ('재무상태표', '은행차입금', kpi.get('bs_debt_bank'))]
    PL_ROWS = [('손익계산서', '매출액',       kpi.get('pl_sales')),
               ('손익계산서', '매출원가',     kpi.get('pl_cogs')),
               ('손익계산서', '매출총이익',   kpi.get('pl_gross')),
               ('손익계산서', '영업이익',     kpi.get('pl_op')),
               ('손익계산서', '세전이익',     kpi.get('pl_pretax')),
               ('손익계산서', '당기순이익',   kpi.get('pl_ni')),
               ('손익계산서', '지배지분순이익', kpi.get('pl_ni_owner')),
               ('손익계산서', '비지배지분순이익', kpi.get('pl_ni_nci'))]

    r = 5
    for section, label, d in (BS_ROWS + PL_ROWS):
        d = d or {}
        ws.cell(r, 1, section)
        ws.cell(r, 2, label)
        ws.cell(r, 3, d.get('code', ''))
        ws.cell(r, 4, d.get('sum', 0) or 0)
        ws.cell(r, 5, d.get('dr_adj', 0) or 0)
        ws.cell(r, 6, d.get('cr_adj', 0) or 0)
        ws.cell(r, 7, d.get('dr_int', 0) or 0)
        ws.cell(r, 8, d.get('cr_int', 0) or 0)
        ws.cell(r, 9, d.get('final', 0) or 0)
        compare = d.get('compare')
        ws.cell(r, 10, compare if compare is not None else None)
        for c in range(1, len(KPI_HEADERS) + 1):
            _style_data_cell(ws.cell(r, c), NUM if c >= 4 else None)
        # 섹션 색상 (구분 컬럼)
        ws.cell(r, 1).fill = SUB_FILL
        ws.cell(r, 1).font = Font(bold=True, color=C_BRAND, name='맑은 고딕', size=10)
        r += 1

    widths = [12, 18, 12, 16, 14, 14, 14, 14, 16, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'D5'

    # ─────────────────────────────────────────────────────────────
    # 시트 6: 회사별 상세 (개별 회사 단위)
    # ─────────────────────────────────────────────────────────────
    ws = wb.create_sheet('회사별 상세')
    _put_title(ws, '회사별 상세', '개별 회사 단위 — 자산총계 / 매출액 / 영업이익 / 당기순이익', span_cols=7)

    bc = payload.get('by_company') or {}
    co_order = []
    seen = set()
    for key in ('assets', 'sales', 'op', 'ni'):
        for x in bc.get(key) or []:
            co = x.get('company')
            if co and co not in seen:
                seen.add(co)
                co_order.append((co, x.get('currency') or '', bool(x.get('is_rollup'))))

    headers = ['회사', '통화', '구분', '자산총계(억)', '매출액(억)', '영업이익(억)', '당기순이익(억)']
    for i, h in enumerate(headers, 1):
        ws.cell(4, i, h)
    _style_header_row(ws, 4, len(headers))

    def _val(metric, co):
        for x in bc.get(metric) or []:
            if x.get('company') == co:
                return x.get('value', 0) or 0
        return 0

    r = 5
    for co, cur, is_rollup in co_order:
        ws.cell(r, 1, co)
        ws.cell(r, 2, cur)
        ws.cell(r, 3, '포함그룹(연결)' if is_rollup else '개별회사')
        ws.cell(r, 4, _val('assets', co) / EOK)
        ws.cell(r, 5, _val('sales',  co) / EOK)
        ws.cell(r, 6, _val('op',     co) / EOK)
        ws.cell(r, 7, _val('ni',     co) / EOK)
        for c in range(1, len(headers) + 1):
            _style_data_cell(ws.cell(r, c), NUM_EOK if c >= 4 else None)
        if is_rollup:
            for c in range(1, len(headers) + 1):
                ws.cell(r, c).fill = PatternFill('solid', start_color=C_BRAND_LIGHT)
        r += 1

    widths2 = [28, 8, 14, 14, 14, 14, 14]
    for i, w in enumerate(widths2, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'D5'

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


@app.route('/consolidation/dashboard/<group_id>/excel')
@login_required
@require_permission('consol.compute')
def consolidation_dashboard_excel(group_id):
    """대시보드 내용을 엑셀(.xlsx)로 다운로드."""
    period = (request.args.get('period') or YEARS_DATA.get('default') or '').strip()
    if not _valid_year(period):
        return '유효하지 않은 기간', 400
    g = consol_get_group(group_id)
    if not g:
        return '존재하지 않는 그룹', 404
    if not _can_access_group(session.get('username'), group_id):
        return '해당 그룹에 접근 권한이 없습니다.', 403
    blocked = _unclosed_file(period)
    if blocked:
        return blocked

    try:
        ctx = _compute_group_internal(group_id, period)
    except (ValueError, RuntimeError) as e:
        return f'대시보드 계산 실패: {e}', 400

    payload = _build_dashboard_payload(ctx, period)

    # rollup 펼침 적용 — JSON 응답과 동일한 구성
    sub_payload_by_label = {}
    for rl in (ctx.get('rollups') or []):
        sub_ctx = rl.get('sub_result')
        if sub_ctx:
            try:
                sub_payload_by_label[rl['name']] = _build_dashboard_payload(sub_ctx, period)
            except Exception:
                pass

    def _expand(buckets, metric_key):
        out = []
        for bk in buckets:
            if bk.get('type') == 'rollup' and bk.get('label') in sub_payload_by_label:
                sub_p = sub_payload_by_label[bk['label']]
                sub_b = (sub_p.get('by_company_grouped') or {}).get(metric_key) or []
                if sub_b:
                    out.extend(sub_b); continue
            out.append(bk)
        return out

    grouped = payload.get('by_company_grouped') or {}
    payload['by_company_grouped'] = {
        'assets': _expand(grouped.get('assets') or [], 'assets'),
        'sales':  _expand(grouped.get('sales')  or [], 'sales'),
        'op':     _expand(grouped.get('op')     or [], 'op'),
        'ni':     _expand(grouped.get('ni')     or [], 'ni'),
    }

    data = _build_dashboard_excel(payload)
    safe_name = re.sub(r'[\\/:*?"<>|]', '_', g.get('name') or 'group')
    fname = f'연결대시보드_{safe_name}_{period}.xlsx'
    return send_file(io.BytesIO(data), as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


def _attach_prior_final(result, group_id, period):
    """전년 4Q 연결정산표 최종값을 같은 그룹으로 재계산해 각 row에 prior_final로 주입.
    result['prior_period'] 도 채우고, 비교 기간(없으면 None)을 반환."""
    prior_period = _prior_q4_period(period)
    prior_final_by_code = {}
    if prior_period and _valid_year(prior_period):
        try:
            prior_ctx = _compute_group_internal(group_id, prior_period)
            for prow in prior_ctx['result']['rows']:
                pcode = str(prow.get('code') or '').strip()
                if pcode and prow.get('kind') in ('detail', 'subtotal', 'formula', 'check'):
                    prior_final_by_code[pcode] = prow.get('final')
        except Exception:
            prior_period = None
            prior_final_by_code = {}
    else:
        prior_period = None

    for row in result['rows']:
        rcode = str(row.get('code') or '').strip()
        row['prior_final'] = prior_final_by_code.get(rcode) if rcode else None

    result['prior_period'] = prior_period
    return prior_period


@app.route('/consolidation/compute/<group_id>/<period>', methods=['POST'])
@login_required
@require_permission('consol.compute')
def consolidation_compute(group_id, period):
    """합산 + 분개 → 최종 산출. 결과 JSON + 엑셀 다운로드 URL.
    포함 그룹(included_groups)이 있으면 그 그룹들을 먼저 실행해 rollup 컬럼으로 합산.
    """
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    g = consol_get_group(group_id)
    if not g:
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403

    try:
        ctx = _compute_group_internal(group_id, period)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400

    result = ctx['result']
    bridge_info = ctx['bridge_info']
    bridge_entries = ctx['bridge_entries']
    adj_entries = ctx['adjustment_entries']
    inter_entries = ctx['intercompany_entries']
    files = ctx['files']
    rollups = ctx['rollups']
    companies = result['companies']

    prior_period = _attach_prior_final(result, group_id, period)

    try:

        # 엑셀 저장
        safe_name = re.sub(r'[\\/:*?"<>|]', '_', g['name'])
        out_name = f'연결정산_{safe_name}_{period}.xlsx'
        out_path = RESULTS_DIR / out_name
        consol_write_excel(result, g['name'], period, str(out_path))

        # JSON 응답 (UI 표시용)
        return jsonify({
            'ok': True,
            'group': g,
            'period': period,
            'prior_period': prior_period,
            'companies': companies,
            'rows': result['rows'],
            'adjustment_count': len(adj_entries),
            'intercompany_count': len(inter_entries),
            'bridge': {
                'applied': bridge_info['applied'],
                'amount': bridge_info['bridge_amount'],
                'bs_dr': bridge_info['bs_dr'],
                'bs_cr': bridge_info['bs_cr'],
                'pl_dr': bridge_info['pl_dr'],
                'pl_cr': bridge_info['pl_cr'],
                'entries': bridge_entries,
            },
            'rollups': [
                {'group_id': r['group_id'],
                 'name': r['name'],
                 'group_name': r['sub_result']['group']['name'],
                 'companies_count': len(r['sub_result']['files']),
                 'adjustment_count': len(r['sub_result']['adjustment_entries']),
                 'intercompany_count': len(r['sub_result']['intercompany_entries']),
                 'bridge_applied': r['sub_result']['bridge_info']['applied'],
                 'bridge_amount': r['sub_result']['bridge_info']['bridge_amount']}
                for r in rollups
            ],
            'file': out_name,
            'download_url': url_for('download_result', filename=out_name),
            'matched_files': [
                {'company': f.get('company'),
                 'currency': (f.get('extracted') or {}).get('currency'),
                 'file': f.get('original_name')}
                for f in files
            ],
        })
    except Exception as e:
        return _json_error(e)


# 계열사별 실적의 시작 분기 — 2026-2Q부터가 본 시스템으로 수행한 본결산이라,
# 그 이전 자료는 정확도가 낮아 혼선을 주므로 조회 대상에서 제외한다.
# ('YYYY-NQ'는 고정폭이라 문자열 비교로 대소 판정 가능)
SYSTEM_CLOSE_START_PERIOD = '2026-2Q'


def _periods_since_system_close():
    """계열사별 실적 조회 가능 결산기간 (YEARS_DATA 정렬 유지 = 최신순)."""
    return [y for y in (YEARS_DATA.get('years') or [])
            if str(y) >= SYSTEM_CLOSE_START_PERIOD]


# ─────────────────────────────────────────────────────────────────────────────
# 계열사별 실적 (주요 계열사 매출액/영업이익/당기순이익 요약표)
# ─────────────────────────────────────────────────────────────────────────────
# 금액은 모두 패키지의 KRW 환산액(PL_MF value) 기준.
#   · 계        = 최상위 연결그룹(글로벌세아) 연결정산표 최종값
#   · 기타      = 계 − (1~14 계열사 합)
#   · SWISSTEX  = 3개사 패키지 합산 + 무형자산상각비(영업이익·당기순이익에만 가산)
#   · TEGRA     = (TEGRA+SAC+DTX) − SWISSTEX
#                 (1) 매출액: 상역 내부거래분개 중 차변회사 SAC/DTX·차변 매출계정 차감
#                 (2) 영업이익·당기순이익: SWISSTEX에서 가산한 무형자산상각비를 다시 가산
AFFIL_SALES_CODE  = '4100000'   # 매출액
AFFIL_OP_CODE     = '4700002'   # 영업이익
AFFIL_NI_CODE     = '4700004'   # 당기순이익
AFFIL_AMORT_CODE  = '4300302'   # 무형자산상각비 (판관비)
AFFIL_EQM_GAIN_CODE = '4401201'  # 지분법평가이익
AFFIL_EQM_LOSS_CODE = '4501201'  # 지분법평가손실
AFFIL_DIV_INCOME_CODE = '4400203'  # 배당수익
# EBITDA 가산 상각비 — 손익계산서가 아니라 현금흐름(패키지 CF 시트 / 현금정산표)에서 가져온다.
# 각 쌍은 판관비(43xxxxx) · 제조원가(53xxxxx).
AFFIL_DEPR_CODES = ['4300301', '5300301',   # 감가상각비
                    '4300302', '5300302',   # 무형자산상각비
                    '4300303', '5300303']   # 사용권자산상각비
# (key, 표시명, [계정코드…]) — 차입금처럼 여러 코드를 합치는 지표가 있어 리스트로 둔다
AFFIL_METRICS = [('sales', '매출액',   [AFFIL_SALES_CODE]),
                 ('op',    '영업이익',  [AFFIL_OP_CODE]),
                 ('ni',    '당기순이익', [AFFIL_NI_CODE]),
                 ('ebitda', 'EBITDA',  None),   # 파생 — 영업이익 + 상각비

                 ('debt',  '차입금',   BORROWING_CODES),
                 ('cash',  '현금',     [CASH_CODE])]

AFFIL_SWISSTEX_COMPANIES = ['UNIQUE, S.A. DE C.V.',
                            'SWISSTEX DIRECT, LLC',
                            'SWISSTEX EL SALVADOR, S.A. DE C.V.']
AFFIL_TEGRA_COMPANIES = ['Tegra, LLC',
                         'Southern Apparel Contractors, S.A.',
                         'Decotex International, LTDA. DE C.V.']
# TEGRA 매출 차감에 쓰는 내부거래 차변회사 (SAC, DTX)
# 분개 파일은 회사를 약칭으로 적으므로 약칭·정식명을 모두 매칭한다.
AFFIL_TEGRA_INTER_DEBIT_COMPANIES = ['SAC', 'DTX',
                                     'Southern Apparel Contractors, S.A.',
                                     'Decotex International, LTDA. DE C.V.']
AFFIL_INTER_GROUP_NAME = '상역'      # 내부거래분개를 가져올 연결그룹
AFFIL_TOTAL_GROUP_NAME = '글로벌세아'  # '계' 컬럼 = 이 그룹 연결정산표 최종

# 표시 순서 — 참조 보고서(계열사별실적.xlsx) 컬럼 순서 그대로
AFFIL_COLUMNS = [
    # 세아상역 당기순이익: 지분법평가이익 차감 + 지분법평가손실 가산
    {'key': 'saeah',     'label': '세아상역',   'kind': 'pkg',   'companies': ['세아상역(개별)'],
     'adjust': {'ni': {'sub': [AFFIL_EQM_GAIN_CODE], 'add': [AFFIL_EQM_LOSS_CODE]}}},
    {'key': 'ssangyong', 'label': '쌍용건설',   'kind': 'group', 'group': '쌍용'},
    # 태림페이퍼·태림포장·JJP·JOP 는 당기순이익에서 배당수익을 차감
    # 티앤제이인베스트먼트는 차입금·현금만 태림페이퍼로 묶어서 본다
    {'key': 'trpaper',   'label': '태림페이퍼', 'kind': 'pkg',
     'companies': ['태림페이퍼', '동원페이퍼'],
     'extra': {'debt': ['티앤제이인베스트먼트'], 'cash': ['티앤제이인베스트먼트']},
     'adjust': {'ni': {'sub': [AFFIL_DIV_INCOME_CODE]}}},
    {'key': 'trpack',    'label': '태림포장',   'kind': 'pkg',
     'companies': ['태림포장', '동림로지스틱', '태림판지'],
     'adjust': {'ni': {'sub': [AFFIL_DIV_INCOME_CODE]}}},
    # JJP·JOP 는 배당수익 차감에 더해 지분법평가이익 차감 · 평가손실 가산
    {'key': 'jjp',       'label': 'JJP',       'kind': 'pkg', 'companies': ['전주페이퍼'],
     'adjust': {'ni': {'sub': [AFFIL_DIV_INCOME_CODE, AFFIL_EQM_GAIN_CODE],
                       'add': [AFFIL_EQM_LOSS_CODE]}}},
    {'key': 'jop',       'label': 'JOP',       'kind': 'pkg',
     'companies': ['전주원파워(개별)', '전주파워', '전주에너지'],
     'adjust': {'ni': {'sub': [AFFIL_DIV_INCOME_CODE, AFFIL_EQM_GAIN_CODE],
                       'add': [AFFIL_EQM_LOSS_CODE]}}},
    {'key': 'indf',      'label': '인디에프',   'kind': 'pkg',   'companies': ['인디에프(연결)']},
    {'key': 'sna',       'label': 'S&A',       'kind': 'pkg',   'companies': ['주식회사 에스앤에이']},
    {'key': 'balmax',    'label': '발맥스',     'kind': 'pkg',   'companies': ['발맥스기술']},
    {'key': 'tegra',     'label': 'TEGRA',     'kind': 'tegra'},
    {'key': 'swisstex',  'label': 'SWISSTEX',  'kind': 'swisstex'},
    {'key': 'wintex',    'label': 'WINTEX',    'kind': 'pkg',   'companies': ['PT. WIN TEXTILE']},
    {'key': 'spinning',  'label': 'SPINNING',  'kind': 'pkg',
     'companies': ['SAE-A SPINNING, S.R.L.(연결)']},
    # 글로벌세아 당기순이익: 지분법평가이익 차감 + 지분법평가손실 가산 (세아상역과 동일)
    {'key': 'globalsae', 'label': '글로벌세아', 'kind': 'pkg',   'companies': ['글로벌세아'],
     'adjust': {'ni': {'sub': [AFFIL_EQM_GAIN_CODE], 'add': [AFFIL_EQM_LOSS_CODE]}}},
    {'key': 'etc',       'label': '기타',       'kind': 'etc'},
    {'key': 'total',     'label': '계',         'kind': 'group', 'group': AFFIL_TOTAL_GROUP_NAME},
]


def _affil_pkg_value(period, company_name, code):
    """(기간, 회사)의 패키지에서 코드 KRW 환산값. 없으면 0.

    손익 지표는 PL_MF, 차입금·현금 같은 잔액 지표는 BS 에 있다. 계정코드가
    두 시트에서 겹치지 않으므로 PL_MF 를 먼저 보고 없으면 BS 를 본다.
    """
    f = _find_uploaded_for(period, company_name)
    if not f:
        return 0.0
    sheets = (f.get('extracted') or {}).get('sheets') or {}
    for sheet in ('PL_MF', 'BS'):
        info = (sheets.get(sheet) or {}).get(str(code))
        if info is None:
            continue
        try:
            return float(info.get('value') or 0)
        except (TypeError, ValueError):
            return 0.0
    return 0.0


def _affil_pkg_depr(period, company_names):
    """여러 회사 패키지의 CF 시트에서 EBITDA 가산 상각비 합계."""
    total = 0.0
    for name in company_names:
        f = _find_uploaded_for(period, name)
        if not f:
            continue
        cf = ((f.get('extracted') or {}).get('sheets') or {}).get('CF') or {}
        for code in AFFIL_DEPR_CODES:
            try:
                total += float((cf.get(code) or {}).get('value') or 0)
            except (TypeError, ValueError):
                pass
    return total


def _affil_pkg_sum(period, company_names, codes):
    """여러 회사 패키지에서 코드(하나 또는 여러 개) 합계 + 실제로 찾은 회사 목록."""
    if isinstance(codes, str):
        codes = [codes]
    total = 0.0
    found = []
    for name in company_names:
        if _find_uploaded_for(period, name):
            found.append(name)
        for code in codes:
            total += _affil_pkg_value(period, name, code)
    return total, found


def _affil_group_finals(period, group_name):
    """연결그룹의 {코드: 연결정산표 최종값} 과 현금정산표 상각비 합계.

    반환 (finals, depr, None) / 실패 시 (None, 0.0, 사유).
    """
    target = _norm_co_local(group_name)
    gid = None
    for g in consol_list_groups():
        if _norm_co_local(g.get('name')) == target:
            gid = g.get('id')
            break
    if not gid:
        return None, 0.0, f'연결그룹 "{group_name}"을 찾을 수 없습니다.'
    try:
        ctx = _compute_group_internal(gid, period)
    except Exception as e:
        return None, 0.0, f'{group_name} 연결실행 실패: {e}'
    finals = {}
    for row in (ctx.get('result') or {}).get('rows') or []:
        code = str(row.get('code') or '').strip()
        if code:
            finals[code] = float(row.get('final') or 0)

    # 상각비는 손익이 아니라 현금정산표에서 — 패키지 쪽과 같은 기준
    depr = 0.0
    try:
        cash = _make_cash_result(ctx, period)
        want = set(AFFIL_DEPR_CODES)
        for sec in cash.get('sections') or []:
            for row in sec.get('rows') or []:
                if str(row.get('cf_code') or '').strip() in want:
                    depr += float(row.get('final') or 0)
    except Exception:
        depr = 0.0
    return finals, depr, None


def _affil_tegra_sales_deduction(period):
    """상역 연결그룹 내부거래분개 중 차변회사가 SAC/DTX이고 차변계정이
    매출계정(41xxxxx)인 행의 차변금액 합계. TEGRA 매출액에서 차감한다.
    분개에 회사 컬럼이 없으면 0 (사유를 함께 반환)."""
    target = _norm_co_local(AFFIL_INTER_GROUP_NAME)
    gid = None
    for g in consol_list_groups():
        if _norm_co_local(g.get('name')) == target:
            gid = g.get('id')
            break
    if not gid:
        return 0.0, 0, f'연결그룹 "{AFFIL_INTER_GROUP_NAME}"을 찾을 수 없어 매출 차감 없음'
    rec = consol_get_journal(gid, period) or {}
    entries = rec.get('intercompany_entries') or []
    wanted = {_norm_co_local(c) for c in AFFIL_TEGRA_INTER_DEBIT_COMPANIES}
    total = 0.0
    hits = 0
    has_company_col = False
    for e in entries:
        dco = e.get('debit_company')
        if dco:
            has_company_col = True
        if _norm_co_local(dco) not in wanted:
            continue
        dcode = str(e.get('debit_code') or '').strip()
        dname = str(e.get('debit_name') or '')
        is_sales = dcode.startswith('41') or ('매출' in dname and '원가' not in dname)
        if not is_sales:
            continue
        total += float(e.get('debit_amt') or 0)
        hits += 1
    note = None
    if not has_company_col and entries:
        note = '내부거래분개에 차변회사 컬럼이 없어 매출 차감을 적용하지 못했습니다.'
    return total, hits, note


def _compute_affiliate_performance(period):
    """계열사별 실적 산출. 반환: {'columns':[...], 'metrics':[...], 'values':{key:{metric:val}}, 'notes':[...]}"""
    notes = []
    values = {}
    missing = {}

    # 1) 패키지 기반 컬럼
    for col in AFFIL_COLUMNS:
        if col['kind'] != 'pkg':
            continue
        vals = {}
        found_any = []
        for mkey, _label, codes in AFFIL_METRICS:
            if codes is None:          # 파생 지표는 아래에서 따로 계산
                continue
            s, found = _affil_pkg_sum(period, col['companies'], codes)
            # 특정 지표에만 합치는 회사 (예: 티앤제이인베스트먼트 차입금 → 태림페이퍼)
            for xco in (col.get('extra') or {}).get(mkey) or []:
                x, xf = _affil_pkg_sum(period, [xco], codes)
                s += x
                found = found + xf
            # 컬럼별 특수 조정 (예: 세아상역 당기순이익 지분법 가감)
            adj = (col.get('adjust') or {}).get(mkey) or {}
            for acode in adj.get('add') or []:
                a, _f = _affil_pkg_sum(period, col['companies'], acode)
                s += a
            for scode in adj.get('sub') or []:
                a, _f = _affil_pkg_sum(period, col['companies'], scode)
                s -= a
            vals[mkey] = s
            found_any = found
        # EBITDA = 영업이익 + 상각비(패키지 CF 시트)
        depr_cos = list(col['companies']) + list((col.get('extra') or {}).get('ebitda') or [])
        vals['ebitda'] = vals.get('op', 0.0) + _affil_pkg_depr(period, depr_cos)
        values[col['key']] = vals
        miss = [c for c in col['companies'] if c not in found_any]
        if miss:
            missing[col['key']] = miss

    # 2) SWISSTEX — 3개사 합 + 무형자산상각비(영업이익·당기순이익에 가산)
    sw = {}
    sw_amort, sw_found = _affil_pkg_sum(period, AFFIL_SWISSTEX_COMPANIES, AFFIL_AMORT_CODE)
    for mkey, _label, codes in AFFIL_METRICS:
        if codes is None:
            continue
        base, _f = _affil_pkg_sum(period, AFFIL_SWISSTEX_COMPANIES, codes)
        sw[mkey] = base + (sw_amort if mkey in ('op', 'ni') else 0.0)
    # 이 열의 영업이익에는 이미 무형자산상각비(sw_amort)가 가산돼 있다.
    # EBITDA 는 영업이익 + 상각비이므로 그만큼 빼지 않으면 두 번 더해진다.
    sw_depr = _affil_pkg_depr(period, AFFIL_SWISSTEX_COMPANIES)
    sw['ebitda'] = sw.get('op', 0.0) + sw_depr - sw_amort
    values['swisstex'] = sw
    sw_miss = [c for c in AFFIL_SWISSTEX_COMPANIES if c not in sw_found]
    if sw_miss:
        missing['swisstex'] = sw_miss

    # 3) TEGRA — (TEGRA+SAC+DTX) − SWISSTEX, 매출 내부거래 차감, 상각비 재가산
    ded, ded_hits, ded_note = _affil_tegra_sales_deduction(period)
    if ded_note:
        notes.append(ded_note)
    tg = {}
    tg_found = []
    for mkey, _label, codes in AFFIL_METRICS:
        if codes is None:
            continue
        base, tg_found = _affil_pkg_sum(period, AFFIL_TEGRA_COMPANIES, codes)
        v = base - sw.get(mkey, 0.0)
        if mkey == 'sales':
            v -= ded
        elif mkey in ('op', 'ni'):      # 상각비 재가산은 손익 지표에만
            v += sw_amort
        tg[mkey] = v
    # TEGRA 도 SWISSTEX 를 뺀 구조라 상각비도 같은 방식으로 빼고,
    # 영업이익에 재가산된 무형자산상각비는 이중 계상되지 않게 차감한다.
    tg['ebitda'] = (tg.get('op', 0.0)
                    + (_affil_pkg_depr(period, AFFIL_TEGRA_COMPANIES) - sw_depr)
                    - sw_amort)
    values['tegra'] = tg
    tg_miss = [c for c in AFFIL_TEGRA_COMPANIES if c not in tg_found]
    if tg_miss:
        missing['tegra'] = tg_miss

    # 4) 연결정산표 기반 컬럼 (쌍용건설, 계)
    for col in AFFIL_COLUMNS:
        if col['kind'] != 'group':
            continue
        finals, depr, err = _affil_group_finals(period, col['group'])
        if err:
            notes.append(err)
            values[col['key']] = {m[0]: 0.0 for m in AFFIL_METRICS}
            continue
        gv = {mkey: sum(finals.get(c, 0.0) for c in codes)
              for mkey, _l, codes in AFFIL_METRICS if codes is not None}
        # EBITDA = 영업이익 + 상각비(현금정산표)
        gv['ebitda'] = gv.get('op', 0.0) + depr
        values[col['key']] = gv

    # 5) 기타 = 계 − (1~14)
    total_vals = values.get('total') or {}
    etc = {}
    for mkey, _label, _codes in AFFIL_METRICS:
        others = sum((values.get(c['key']) or {}).get(mkey, 0.0)
                     for c in AFFIL_COLUMNS if c['kind'] not in ('etc',) and c['key'] != 'total')
        etc[mkey] = (total_vals.get(mkey, 0.0) or 0.0) - others
    values['etc'] = etc

    columns = [{'key': c['key'], 'label': c['label'], 'kind': c['kind'],
                'missing': missing.get(c['key']) or []} for c in AFFIL_COLUMNS]
    return {
        'columns': columns,
        'metrics': [{'key': m[0], 'label': m[1], 'codes': m[2]} for m in AFFIL_METRICS],
        'values': values,
        'notes': notes,
        'tegra_sales_deduction': ded,
        'tegra_sales_deduction_rows': ded_hits,
        'swisstex_amort': sw_amort,
    }


def _affil_period_label(period):
    """'2026-2Q' → ('2026. 2Q', '2026년 2분기')"""
    m = re.match(r'^(\d{4})-(\d)Q$', str(period or ''))
    if not m:
        return str(period or ''), str(period or '')
    y, q = m.group(1), m.group(2)
    return f'{y}. {q}Q', f'{y}년 {q}분기'


# ─────────────────────────────────────────────────────────────────────────────
# 지주비율 현황 — 자회사 주식가액 ÷ 자산총계
# ─────────────────────────────────────────────────────────────────────────────
HOLDING_GROUP_NAME = '글로벌세아'      # 연결조정분개를 볼 연결그룹 = 지주회사
HOLDING_EQUITY_CODE = '1210107'        # 지분법적용투자주식
HOLDING_ASSET_CODE = '1000000'         # 자산총계 (지주회사 패키지 BS)
# 지분법적용투자회사 — 연결조정분개의 회사 표기 기준
HOLDING_SUBSIDIARIES = ['상역', 'KIF', 'KSA', 'KSS', 'SSY']
HOLDING_START_PERIOD = '2025-4Q'       # 조회 가능 최초 결산기간


def _holding_periods():
    """지주비율 조회 가능 결산기간 (YEARS_DATA 정렬 유지 = 최신순)."""
    return [y for y in (YEARS_DATA.get('years') or [])
            if str(y) >= HOLDING_START_PERIOD]


def _compute_holding_ratio(period):
    """지주비율 = 자회사 지분법적용투자주식 합계 ÷ 지주회사 자산총계."""
    grp = next((g for g in consol_list_groups()
                if _norm_co_local(g.get('name')) == _norm_co_local(HOLDING_GROUP_NAME)), None)
    if not grp:
        raise ValueError(f'연결그룹 "{HOLDING_GROUP_NAME}"을 찾을 수 없습니다.')

    rec = consol_get_journal(grp['id'], period) or {}
    entries = rec.get('adjustment_entries') or []

    # 투자-자본 상계에서 지분법적용투자주식은 대변에 온다. 회사별로 합산한다.
    by_co = {c: 0.0 for c in HOLDING_SUBSIDIARIES}
    for e in entries:
        co = str(e.get('credit_company') or '').strip()
        if co not in by_co:
            continue
        if str(e.get('credit_code') or '').strip() != HOLDING_EQUITY_CODE:
            continue
        by_co[co] += float(e.get('credit_amt') or 0)

    f = _find_uploaded_for(period, HOLDING_GROUP_NAME)
    bs = ((f.get('extracted') or {}).get('sheets') or {}).get('BS') if f else None
    total_assets = float(((bs or {}).get(HOLDING_ASSET_CODE) or {}).get('value') or 0)

    notes = []
    if not entries:
        notes.append(f'{period} {HOLDING_GROUP_NAME} 연결조정분개가 업로드되지 않았습니다.')
    elif not any(by_co.values()):
        notes.append('연결조정분개에서 지분법적용투자주식(대변)을 찾지 못했습니다. '
                     '분개에 대변회사 표기가 있는지 확인하세요.')
    if not f:
        notes.append(f'{HOLDING_GROUP_NAME} 패키지가 업로드되지 않아 자산총계를 계산할 수 없습니다.')

    equity_total = sum(by_co.values())
    ratio = (equity_total / total_assets * 100) if total_assets else None

    # 지주회사 요건(50%)을 벗어나려면 얼마가 필요한지.
    #   자산 증액: 주식가액 고정, E / (A + x) = 50%  →  x = 2E − A
    #   주식 감액: 주식을 현금 등으로 바꿔 자산총계는 그대로, (E − y) / A = 50%  →  y = E − 0.5A
    gap = None
    if total_assets:
        gap = {'asset_increase': 2 * equity_total - total_assets,
               'equity_decrease': equity_total - 0.5 * total_assets}

    return {
        'period': period,
        'group': HOLDING_GROUP_NAME,
        'rows': [{'company': c, 'amount': by_co[c],
                  'share': (by_co[c] / equity_total * 100) if equity_total else 0.0}
                 for c in HOLDING_SUBSIDIARIES],
        'equity_total': equity_total,
        'total_assets': total_assets,
        'ratio': ratio,
        'gap': gap,
        'threshold': 50.0,
        'notes': notes,
    }


@app.route('/holding-ratio')
@login_required
@require_permission('affiliate.performance')
def holding_ratio_page():
    """지주비율 현황 페이지."""
    periods = _holding_periods()
    year = request.args.get('year') or YEARS_DATA.get('default')
    if year not in periods:
        year = periods[0] if periods else YEARS_DATA.get('default')
    return render_template('holding_ratio.html',
                           year=year,
                           years=periods,
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/holding-ratio/data')
@login_required
@require_permission('affiliate.performance')
def holding_ratio_data():
    period = (request.args.get('year') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    blocked = _unclosed_json(period)
    if blocked:
        return blocked
    try:
        d = _compute_holding_ratio(period)
        d['provisional'] = not _is_locked(period)
        return jsonify(d)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        return _json_error(e)


@app.route('/affiliate-performance')
@login_required
@require_permission('affiliate.performance')
def affiliate_performance_page():
    """계열사별 실적 페이지."""
    periods = _periods_since_system_close()
    year = request.args.get('year') or YEARS_DATA.get('default')
    if year not in periods:
        year = periods[0] if periods else YEARS_DATA.get('default')
    return render_template('affiliate_performance.html',
                           year=year,
                           years=periods,
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/affiliate-performance/data')
@login_required
@require_permission('affiliate.performance')
def affiliate_performance_data():
    """계열사별 실적 계산 결과 JSON."""
    period = (request.args.get('year') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if period < SYSTEM_CLOSE_START_PERIOD:
        return jsonify({'error': f'{SYSTEM_CLOSE_START_PERIOD}부터 조회할 수 있습니다. '
                                 '이전 기간은 본 시스템 본결산 이전 자료라 제공하지 않습니다.'}), 400
    blocked = _unclosed_json(period)
    if blocked:
        return blocked
    try:
        data = _compute_affiliate_performance(period)
    except Exception as e:
        return jsonify({'error': f'계산 실패: {e}'}), 500
    pl, tl = _affil_period_label(period)
    data.update({'year': period, 'period_label': pl, 'title_period': tl,
                 'provisional': not _is_locked(period)})
    return jsonify(data)


@app.route('/affiliate-performance/excel')
@login_required
@require_permission('affiliate.performance')
def affiliate_performance_excel():
    """계열사별 실적 엑셀 다운로드 — 참조 보고서와 동일 레이아웃(단위: 억원)."""
    period = (request.args.get('year') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if period < SYSTEM_CLOSE_START_PERIOD:
        return jsonify({'error': f'{SYSTEM_CLOSE_START_PERIOD}부터 조회할 수 있습니다.'}), 400
    blocked = _unclosed_file(period)
    if blocked:
        return blocked
    data = _compute_affiliate_performance(period)
    plabel, tlabel = _affil_period_label(period)

    from openpyxl import Workbook as _WB
    from openpyxl.styles import Font as _F, Alignment as _A, Border as _B, Side as _S, PatternFill as _P
    wb = _WB()
    ws = wb.active
    ws.title = '계열사별실적'
    thin = _S(style='thin', color='B0B0B0')
    bd = _B(left=thin, right=thin, top=thin, bottom=thin)
    ctr = _A(horizontal='center', vertical='center')

    ws['A2'] = f'{tlabel} 주요 계열사별 실적'
    ws['A2'].font = _F(bold=True, size=13, name='맑은 고딕')

    ws['A3'] = '[단위 : 억원]'
    ws['A3'].font = _F(size=9, name='맑은 고딕')
    ws.merge_cells('A3:B3')
    cols = data['columns']
    for i, c in enumerate(cols):
        cell = ws.cell(3, 3 + i, c['label'])
        cell.font = _F(bold=True, size=10, name='맑은 고딕')
        cell.alignment = ctr
        cell.border = bd
        cell.fill = _P('solid', start_color='DDEBF7')

    ws['A4'] = plabel
    ws['A4'].font = _F(bold=True, size=10, name='맑은 고딕')
    ws['A4'].alignment = ctr
    ws.merge_cells('A4:A6')
    ws['A4'].border = bd

    for r, m in enumerate(data['metrics']):
        row = 4 + r
        lc = ws.cell(row, 2, m['label'])
        lc.font = _F(size=10, name='맑은 고딕')
        lc.alignment = _A(horizontal='center', vertical='center')
        lc.border = bd
        ws.cell(row, 1).border = bd
        for i, c in enumerate(cols):
            v = (data['values'].get(c['key']) or {}).get(m['key'], 0.0) or 0.0
            cell = ws.cell(row, 3 + i, round(v / 100000000.0))   # 억원
            cell.number_format = '#,##0;(#,##0)'
            cell.font = _F(size=10, name='맑은 고딕')
            cell.border = bd

    ws.column_dimensions['A'].width = 11
    ws.column_dimensions['B'].width = 12
    for i in range(len(cols)):
        ws.column_dimensions[chr(ord('C') + i) if i < 24 else 'Z'].width = 11

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    safe = re.sub(r'[\\/:*?"<>|]', '_', period)
    return send_file(buf, as_attachment=True,
                     download_name=f'계열사별실적_{safe}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ─────────────────────────────────────────────────────────────────────────────
# 내부거래 검토 — 내부거래조정분개 적정성 (차입금)
# ─────────────────────────────────────────────────────────────────────────────
# 분개의 차변회사는 약칭(GCT, SAC …)이나 통칭(에스앤에이의류 …)으로 들어온다.
# 약칭↔회사명은 패키지 Master 시트(D열 CODE)에서 읽고, 거기에 없는 것만 아래 표로 보완한다.
INTER_ABBR_OVERRIDES = {
    'KSA_A': '세아상역(개별)',
    'SWD':   'SWISSTEX DIRECT, LLC',
    'PSC':   'PT.SJ CONSULTING',
    'DASOL': 'DASOLTEX, S.A.',
    'KVM':   '발맥스기술',
    'SNS':   'S&S INDUSTRIAL PARK SOCIEDAD ANONIMA DE CAPITAL VARIABLE',
    '에스앤에이의류': '주식회사 에스앤에이',
}
_INTER_ABBR_CACHE = {}

# 환산 반올림 노이즈(±수원)를 차이로 잡지 않기 위한 허용오차(원)
INTER_DIFF_TOL = 1000

# 분개에 차변회사가 비어 있는 건의 표기
INTER_NO_COMPANY = '(회사 미기재)'

# 분개에서 하위 연결그룹 전체를 하나의 실체로 적는 표기 → 그 그룹의 합산과 비교한다
class _GroupAliasMap(dict):
    """분개에서 하위 연결그룹 전체를 하나로 적는 표기 → 그룹명 (표기 흔들림 허용)."""

    def get_norm(self, token):
        return {_norm_co_local(k): v for k, v in self.items()}.get(_norm_co_local(token))


INTER_GROUP_ALIASES = _GroupAliasMap({'KTLP_연결': '태림'})

# 분개에 차변회사가 전혀 없는 그룹(태림·쌍용·글로벌세아)은 회사별로 나눌 수 없으므로
# 계열 전체를 한 줄로 합산해 비교한다. 회사 컬럼이 있는 분개를 올리면 자동으로 회사별로 바뀐다.
INTER_ROLLUP_SUFFIX = '계열'


def _inter_abbr_map(period):
    """패키지 Master 시트에서 {약칭: 회사명} 수집 (기간별 1회 캐시)."""
    if period in _INTER_ABBR_CACHE:
        return _INTER_ABBR_CACHE[period]
    out = {}
    for f in uploaded_files:
        if f.get('year') != period or not f.get('path'):
            continue
        try:
            from openpyxl import load_workbook as _lw
            wb = _lw(f['path'], data_only=True, read_only=True)
            if 'Master' not in wb.sheetnames:
                wb.close(); continue
            for row in wb['Master'].iter_rows(min_row=3, values_only=True):
                if not row or len(row) < 4:
                    continue
                code = _norm_co_local(row[3])
                name = str(row[0] or row[1] or '').strip()
                if code and name and code not in out:
                    out[code] = name
            wb.close()
            break            # Master 는 전 회사 공통이라 1개만 읽으면 충분
        except Exception:
            continue
    for k, v in INTER_ABBR_OVERRIDES.items():
        out.setdefault(_norm_co_local(k), v)
    _INTER_ABBR_CACHE[period] = out
    return out


# 검증 구분 — 차입금(부채)은 분개에서 차변으로, 대여금(자산)은 대변으로 제거된다.
INTER_KINDS = {
    'loan': {'label': '차입금', 'sheets': ('CF2_연결', 'CF3_연결'),
             'only': None, 'primary': 'debit', 'col': '분개 차변'},
    'lend': {'label': '대여금', 'sheets': ('CF1_연결',),
             'only': {'1110401', '1210201'}, 'primary': 'credit', 'col': '분개 대변'},
}


def _inter_kind(kind):
    return INTER_KINDS.get(kind) or INTER_KINDS['loan']


def _inter_loan_codes(period, companies, kind='loan'):
    """검증 구분에 해당하는 CF 시트의 계정코드 집합 (계정명 포함)."""
    spec = _inter_kind(kind)
    codes = {}
    for c in companies:
        f = _find_uploaded_for(period, c)
        if not f:
            continue
        sheets = (f.get('extracted') or {}).get('sheets') or {}
        for sh in spec['sheets']:
            for key, info in (sheets.get(sh) or {}).items():
                k = str(key)
                if '::' not in k:
                    continue
                code = k.split('::', 1)[0]
                if spec['only'] and code not in spec['only']:
                    continue
                nm = str(info.get('kor') or '').split(' / ')[0]
                codes.setdefault(code, nm)
    return codes


def _inter_pkg_end_balance(period, company, kind='loan'):
    """회사 패키지의 해당 CF 시트에서 {계정코드: 기말금액(KRW 환산)}."""
    spec = _inter_kind(kind)
    f = _find_uploaded_for(period, company)
    if not f:
        return None
    sheets = (f.get('extracted') or {}).get('sheets') or {}
    out = {}
    for sh in spec['sheets']:
        for key, info in (sheets.get(sh) or {}).items():
            k = str(key)
            if '::' not in k:
                continue
            code, label = k.split('::', 1)
            if '기말' not in label or (spec['only'] and code not in spec['only']):
                continue
            try:
                out[code] = out.get(code, 0.0) + float(info.get('value') or 0)
            except (TypeError, ValueError):
                pass
    return out


def _inter_journal_debits(group_id, period, loan_codes, kind='loan'):
    """내부거래조정분개의 제거액을 (회사 표기, 계정) 별로 집계.

    차입금(부채)은 순차변(차변 − 대변), 대여금(자산)은 순대변(대변 − 차변)으로
    본다. 쌍용처럼 반대편에 음수로 적는 경우가 있어 한쪽만 보면 누락된다.
    """
    primary = _inter_kind(kind)['primary']
    order = (('debit', 1.0), ('credit', -1.0)) if primary == 'debit' else             (('credit', 1.0), ('debit', -1.0))
    rec = consol_get_journal(group_id, period) or {}
    out = {}
    for e in rec.get('intercompany_entries') or []:
        for side, sign in order:
            code = str(e.get(f'{side}_code') or '').strip()
            if code not in loan_codes:
                continue
            amt = float(e.get(f'{side}_amt') or 0) * sign
            if not amt:
                continue
            co = str(e.get(f'{side}_company') or '').strip() or INTER_NO_COMPANY
            out[(co, code)] = out.get((co, code), 0.0) + amt
    return {k: v for k, v in out.items() if abs(v) >= 1}


INTER_MEMO_PATH = Path('inter_review_memos.json')
_inter_memo_lock = threading.Lock()


def _load_inter_memos():
    if not INTER_MEMO_PATH.exists():
        return {}
    try:
        with open(INTER_MEMO_PATH, encoding='utf-8') as f:
            return json.load(f) or {}
    except (json.JSONDecodeError, OSError):
        return {}


def _save_inter_memos(data):
    with _inter_memo_lock:
        _atomic_write_json(INTER_MEMO_PATH, data)


def _inter_memo_key(group_id, company, code):
    """사유는 기간에 매이지 않는다 — 구조적 차이는 분기마다 반복되기 때문."""
    return f'{group_id}|{company}|{code}'


def _inter_group_end_balance(period, group_name, kind):
    """연결그룹의 연결 후 기말잔액 — 분개가 계열 합산으로 적힌 경우의 비교 대상.

    소속 회사 합산에서 그 그룹이 자체 분개로 이미 제거한 금액을 뺀다.
    상위 그룹 분개는 이 잔액만큼만 제거하기 때문이다.
    """
    grp = next((x for x in consol_list_groups() if x.get('name') == group_name), None)
    if not grp:
        return None
    out = {}
    for c in _all_leaf_companies(grp['id'], period):
        for code, v in (_inter_pkg_end_balance(period, c, kind) or {}).items():
            out[code] = out.get(code, 0.0) + v
    for (_co, code), amt in _inter_journal_debits(grp['id'], period, out, kind).items():
        out[code] = out.get(code, 0.0) - amt
    return out


def _inter_group_contains(group_id, target, depth=0):
    g = consol_get_group(group_id) or {}
    if depth > 8:
        return False
    for sub in (g.get('included_groups') or []):
        if sub == target or _inter_group_contains(sub, target, depth + 1):
            return True
    return False


def _inter_ancestor_groups(group_id):
    """이 그룹을 (간접 포함까지) 품고 있는 상위 연결그룹들."""
    return [x for x in consol_list_groups()
            if x['id'] != group_id and _inter_group_contains(x['id'], group_id)]


def _inter_parent_adjustments(group_id, period, kind, codes, own, alias_label, abbr, idx):
    """상위 그룹 분개 중 이 그룹(계열 표기 또는 소속 회사)에 걸린 제거액.

    하위 그룹 잔액의 일부는 상위 그룹에서 제거되므로, 그것까지 더해야 대차가 맞는다.
    """
    gname = (consol_get_group(group_id) or {}).get('name')
    adj, sources = {}, []
    for anc in _inter_ancestor_groups(group_id):
        got = False
        for (co, code), amt in _inter_journal_debits(anc['id'], period, codes, kind).items():
            if INTER_GROUP_ALIASES.get_norm(co) == gname:
                target = alias_label
            else:
                name = _inter_resolve_company(co, abbr, idx)
                if not name or _norm_co_local(name) not in own:
                    continue
                target = name
            adj[(target, code)] = adj.get((target, code), 0.0) + amt
            got = True
        if got:
            sources.append(anc['name'])
    return adj, sources


def _inter_company_index(period):
    """{정규화 회사명: 회사명} — 분개의 회사 표기를 패키지 회사명으로 되돌리기 위한 색인."""
    names = set()
    for grp in consol_list_groups():
        g = consol_get_group(grp['id']) or {}
        names.update(c for c in (g.get('companies') or []) if c)
    idx = {}
    for n in names:
        idx.setdefault(_norm_co_local(n), n)
        # '(개별)' / '(연결)' 을 뗀 형태로도 찾을 수 있게
        base = re.sub(r'(개별|연결)$', '', _norm_co_local(n))
        if base:
            idx.setdefault(base, n)
    return idx


def _inter_resolve_company(token, abbr, idx):
    """분개의 차변회사 표기(약칭·정식명·축약형) → 패키지 회사명. 못 찾으면 None."""
    t = str(token or '').strip()
    if not t or t == INTER_NO_COMPANY:
        return None
    # 괄호·공백·언더바 표기 차이를 견디도록 정규화 기준으로 비교한다
    n = _norm_co_local(t)
    # 1) 패키지 Master 시트의 CODE(약칭) 및 별칭표
    name = abbr.get(n)
    if name:
        return idx.get(_norm_co_local(name), name)
    # 2) 회사명 직접 매칭 ('(개별)'·'(연결)' 표기 차이 허용)
    for key in (n, re.sub(r'(개별|연결)$', '', n)):
        if key and key in idx:
            return idx[key]
    # 3) 유일하게 앞부분이 일치하는 회사가 있으면 그것으로
    hits = {v for k, v in idx.items() if n and (k.startswith(n) or n.startswith(k))}
    return hits.pop() if len(hits) == 1 else None


def _inter_review(group_id, period, kind='loan'):
    """내부거래분개(차변 차입금) ↔ 패키지 CF2/CF3 연결범위 기말잔액 대조.

    하위 연결그룹(예: 상역 밑의 태림·GIT)의 회사는 그 그룹에서 따로 검토하므로
    여기서는 제외하고, 선택한 그룹에 직접 소속된 회사만 대상으로 한다.
    """
    g = consol_get_group(group_id)
    if not g:
        raise ValueError('존재하지 않는 연결그룹입니다.')
    companies = [c for c in (g.get('companies') or []) if c]
    own = {_norm_co_local(c) for c in companies}
    loan_codes = _inter_loan_codes(period, companies, kind)
    abbr = _inter_abbr_map(period)

    jr = _inter_journal_debits(group_id, period, loan_codes, kind)

    idx = _inter_company_index(period)
    gmap = {_norm_co_local(k): v for k, v in INTER_GROUP_ALIASES.items()}

    def resolve(a):
        return _inter_resolve_company(a, abbr, idx)

    bal_cache = {}
    rows, unresolved = [], set()
    seen = set()
    for co, code in sorted(jr):
        gname = gmap.get(_norm_co_local(co))
        if gname:                          # 하위 연결그룹 전체를 가리키는 표기
            name = gname + INTER_ROLLUP_SUFFIX
            if name not in bal_cache:
                bal_cache[name] = _inter_group_end_balance(period, gname, kind)
        else:
            name = resolve(co)
            if name and _norm_co_local(name) not in own:
                continue                  # 하위 연결그룹 소속 → 제외
            if not name and co != INTER_NO_COMPANY:
                unresolved.add(co)
            if name and name not in bal_cache:
                bal_cache[name] = _inter_pkg_end_balance(period, name, kind)
        bal = (bal_cache.get(name) or {}) if name else {}
        rows.append({'abbr': co, 'company': name or '', 'code': code,
                     'account': loan_codes.get(code, ''),
                     'journal': jr[(co, code)],
                     'package': bal.get(code),
                     'has_pkg': name is not None and bal_cache.get(name) is not None})
        seen.add((name, code))

    # 패키지에는 잔액이 있는데 분개가 없는 경우도 드러낸다
    for c in companies:
        bal = bal_cache.get(c)
        if bal is None:
            bal = _inter_pkg_end_balance(period, c, kind)
            bal_cache[c] = bal
        for code, v in (bal or {}).items():
            if abs(v) < 1 or (c, code) in seen:
                continue
            rows.append({'abbr': '', 'company': c, 'code': code,
                         'account': loan_codes.get(code, ''),
                         'journal': 0.0, 'package': v, 'has_pkg': True})

    # 분개에 차변회사가 하나도 없으면 회사별로 나눌 수 없으므로 계열 전체를 한 줄로 합산
    rollup = (g['name'] + INTER_ROLLUP_SUFFIX) if (
        jr and all(co == INTER_NO_COMPANY for co, _ in jr)) else None
    if rollup:
        for r in rows:
            r['company'], r['abbr'] = rollup, ''

    # 같은 회사·계정이 여러 약칭으로 들어온 경우 합산
    merged = {}
    for r in rows:
        m = merged.get((r['company'], r['code']))
        if m is None:
            merged[(r['company'], r['code'])] = dict(r)
            continue
        m['journal'] += r['journal']
        if r['package'] is not None:
            m['package'] = (m['package'] or 0) + r['package']
        m['has_pkg'] = m['has_pkg'] or r['has_pkg']
    rows = list(merged.values())

    # 상위 그룹에서 제거된 금액을 별도 열로 더해 차이를 다시 계산한다
    alias_label = rollup or (g['name'] + INTER_ROLLUP_SUFFIX)
    padj, psources = _inter_parent_adjustments(
        group_id, period, kind, loan_codes, own, alias_label, abbr, idx)
    if rollup:                       # 계열 합산 모드에선 상위 조정도 한 줄로 모은다
        collapsed = {}
        for (_co, code), amt in padj.items():
            collapsed[(rollup, code)] = collapsed.get((rollup, code), 0.0) + amt
        padj = collapsed
    by_key = {}
    for r in rows:
        r['parent'] = 0.0
        by_key[(r['company'], r['code'])] = r
    for (co, code), amt in padj.items():
        r = by_key.get((co, code))
        if r is None:
            r = {'abbr': '', 'company': co, 'code': code,
                 'account': loan_codes.get(code, ''), 'journal': 0.0,
                 'package': None, 'has_pkg': False, 'parent': 0.0}
            rows.append(r)
            by_key[(co, code)] = r
        r['parent'] += amt

    for r in rows:
        total = r['journal'] + r['parent']
        r['diff'] = (total - r['package']) if r['package'] is not None else None

    memos = _load_inter_memos()
    for r in rows:
        r['memo'] = memos.get(_inter_memo_key(group_id, r['company'], r['code']), '')

    rows.sort(key=lambda r: (-(abs(r['diff']) if r['diff'] is not None else 0),
                             r['company'], r['code']))
    return {
        'group': g['name'], 'period': period, 'rollup': rollup,
        'kind': kind, 'kind_label': _inter_kind(kind)['label'],
        'col_label': f"{g['name']} 연결조정",
        'parent_label': (' · '.join(psources) + ' 연결조정') if psources else None,
        'total_parent': sum(r['parent'] for r in rows),
        'side_label': _inter_kind(kind)['col'],
        'rows': rows,
        'unresolved': sorted(unresolved),
        'loan_codes': [{'code': c, 'name': n} for c, n in sorted(loan_codes.items())],
        'total_journal': sum(r['journal'] for r in rows),
        'total_package': sum(r['package'] or 0 for r in rows),
        'tol': INTER_DIFF_TOL,
        'ng': sum(1 for r in rows if r['diff'] is None or abs(r['diff']) >= INTER_DIFF_TOL),
    }


@app.route('/inter-review')
@login_required
@require_permission('inter.review')
def inter_review_page():
    year = request.args.get('year') or YEARS_DATA.get('default')
    if not _valid_year(year):
        year = YEARS_DATA.get('default')
    return render_template('inter_review.html',
                           year=year, years=YEARS_DATA['years'],
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/inter-review/memo', methods=['POST'])
@login_required
@require_permission('inter.review')
def inter_review_memo():
    d = request.get_json(silent=True) or {}
    gid = str(d.get('group_id') or '').strip()
    company = str(d.get('company') or '').strip()
    code = str(d.get('code') or '').strip()
    text = str(d.get('memo') or '').strip()[:500]
    if not gid or not code:
        return jsonify({'error': '대상이 지정되지 않았습니다.'}), 400
    if not _can_access_group(session.get('username'), gid):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    memos = _load_inter_memos()
    key = _inter_memo_key(gid, company, code)
    if text:
        memos[key] = text
    else:
        memos.pop(key, None)
    _save_inter_memos(memos)
    return jsonify({'ok': True, 'memo': text})


@app.route('/inter-review/data')
@login_required
@require_permission('inter.review')
def inter_review_data():
    gid = (request.args.get('group_id') or '').strip()
    period = (request.args.get('year') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if not _can_access_group(session.get('username'), gid):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    try:
        return jsonify(_inter_review(gid, period, request.args.get('kind') or 'loan'))
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        return _json_error(e)


# ─────────────────────────────────────────────────────────────────────────────
# 보고용 재무제표 (공시 양식 BS/PL/CF — 연결정산표·현금정산표에서 산출)
# ─────────────────────────────────────────────────────────────────────────────
# report_mapping.json 구조
#   statements.{BS|PL|CF}.lines[] : {row, level, name, kind(detail|subtotal), codes[]}
#   formulas.{표}.{라인명}         : [('+'|'-', 참조 라인명), ...]  ← 하위 합으로 안 되는 총계
#   cash_specials.{라인명}         : 현금정산표 특수행 키 (net_income/fx_effect/…)
#   entity_names.{그룹명}          : 보고서 회사명
REPORT_MAPPING_PATH = Path('report_mapping.json')
_REPORT_MAPPING_CACHE = {'mtime': None, 'data': None}


def _load_report_mapping():
    """매핑 로드 (파일 수정 시각 기준 캐시)."""
    try:
        mt = REPORT_MAPPING_PATH.stat().st_mtime
    except OSError:
        return None
    if _REPORT_MAPPING_CACHE['mtime'] == mt:
        return _REPORT_MAPPING_CACHE['data']
    try:
        with open(REPORT_MAPPING_PATH, encoding='utf-8') as f:
            data = json.load(f)
    except (json.JSONDecodeError, OSError):
        return None
    _REPORT_MAPPING_CACHE.update(mtime=mt, data=data)
    return data


# 화면에서 추가한 보고 계정 · 수기조정 저장소.
# report_mapping.json 은 git 으로 배포되므로 서버에서 고친 내용은 여기에 따로 둔다.
REPORT_OVERRIDES_PATH = Path('report_overrides.json')
_report_ovr_lock = threading.Lock()


def _load_report_overrides():
    if not REPORT_OVERRIDES_PATH.exists():
        return {'lines': {}, 'manuals': {}}
    try:
        with open(REPORT_OVERRIDES_PATH, encoding='utf-8') as f:
            d = json.load(f) or {}
    except (json.JSONDecodeError, OSError):
        return {'lines': {}, 'manuals': {}}
    d.setdefault('lines', {})
    d.setdefault('manuals', {})
    return d


def _save_report_overrides(data):
    with _report_ovr_lock:
        _atomic_write_json(REPORT_OVERRIDES_PATH, data)


def _report_manual_key(group_id, period, stmt):
    return f'{group_id}|{period}|{stmt}'


def _report_merged_lines(mapping, overrides, stmt):
    """기본 매핑 + 화면에서 추가한 계정을 합친 라인 목록.

    추가 계정이 가져간 코드는 원래 있던 라인에서 빼서 이중계상을 막는다
    (예: '기타…' 에 묶여 있던 계정을 별도 줄로 뽑아내는 경우).
    """
    base = [dict(l) for l in (mapping.get('statements', {}).get(stmt) or {}).get('lines') or []]
    added = (overrides.get('lines') or {}).get(stmt) or []
    if not added:
        return base
    claimed = set()
    for a in added:
        claimed |= set(a.get('codes') or [])
    if claimed:
        for l in base:
            if l.get('codes'):
                l['codes'] = [c for c in l['codes'] if c not in claimed]
    for i, a in enumerate(added, 1):
        after = float(a.get('after_row') or 0)
        base.append({'row': after + i / 1000.0,
                     'level': int(a.get('level') or 2),
                     'name': a.get('name') or '(이름 없음)',
                     'kind': 'detail',
                     'codes': list(a.get('codes') or []),
                     'added_id': a.get('id')})
    base.sort(key=lambda x: float(x['row']))
    return base


def _report_period_labels(period):
    """'2026-2Q' → (당기 라벨, 전기 라벨, 전기 결산기간)"""
    m = re.match(r'^(\d{4})-(\d)Q$', str(period or ''))
    if not m:
        return period, '', None
    y, q = int(m.group(1)), int(m.group(2))
    end_md = {1: '03월 31일', 2: '06월 30일', 3: '09월 30일', 4: '12월 31일'}[q]
    cur_bs = f'{y}년 {end_md} 현재'
    cur_pl = f'{y}년 01월 01일부터 {y}년 {end_md}까지'
    prior = f'{y-1}-4Q'
    pri_bs = f'{y-1}년 12월 31일 현재'
    # PL 전기는 전년 '동기' 기준. 전년 동분기 자료가 없어 연간 자료를 월할계산한다.
    pri_pl = f'{y-1}년 01월 01일부터 {y-1}년 {end_md}까지'
    if q != 4:
        pri_pl += ' (월할계산)'
    return {'bs': (cur_bs, pri_bs), 'pl': (cur_pl, pri_pl)}, prior, q


def _report_values(ctx, cash, stmt, mapping, lines=None, manuals=None, prior_factor=1.0,
                   prior_cash=None):
    """보고서 한 종류의 라인별 (당기, 전기) 금액 산출.

    lines   : 병합된 라인 목록 (기본 매핑 + 추가 계정). 없으면 기본 매핑 사용.
    manuals : {라인키(str): {'amount':n,'memo':..}} — 상세 라인 당기금액에 가산.
    """
    if lines is None:
        lines = (mapping.get('statements', {}).get(stmt) or {}).get('lines') or []
    manuals = manuals or {}

    # 코드 → (당기, 전기)
    src = {}
    if stmt == 'CF':
        # 전기: 전년 4Q 현금정산표 값을 분기수만큼 월할 (PL 과 동일 규칙)
        pcash_src = {}
        for sec in ((prior_cash or {}).get('sections') or []):
            for row in (sec.get('rows') or []):
                c = str(row.get('cf_code') or '').strip()
                if c:
                    pcash_src[c] = float(row.get('final') or 0) * prior_factor
        for sec in (cash.get('sections') or []):
            for row in (sec.get('rows') or []):
                c = str(row.get('cf_code') or '').strip()
                if c:
                    src[c] = (float(row.get('final') or 0), pcash_src.get(c, 0.0))
    else:
        for row in (ctx.get('result') or {}).get('rows') or []:
            c = str(row.get('code') or '').strip()
            if c:
                if stmt == 'BS':
                    # 재무상태표 전기는 항상 전년말 (_report_prepare_ctx 의 prior_ye_final)
                    pv = row.get('prior_ye_final')
                    if pv is None and 'prior_ye_final' not in row:
                        pv = row.get('prior_final')        # 이전 방식으로 만든 ctx 호환
                    src[c] = (float(row.get('final') or 0), float(pv or 0))
                    continue
                # 손익은 기간 누적이라 전년 연간액을 분기수만큼 월할해 동기와 맞춘다
                src[c] = (float(row.get('final') or 0),
                          float(row.get('prior_final') or 0) * prior_factor)

    # 라인 키는 '행번호' — 같은 이름의 라인(유동 사채 ↔ 비유동 사채 등)이
    # 서로 값을 덮어쓰지 않도록 이름 대신 고유 행번호로 관리한다.
    vals = {}                      # row → [당기, 전기]
    by_name = {}                   # 이름 → row (계산식 참조용, 마지막 승자 아닌 첫 소계 우선)
    for l in lines:
        nm = l['name']
        if nm not in by_name or (l['kind'] == 'subtotal' and lines[[x['row'] for x in lines].index(by_name[nm])]['kind'] != 'subtotal'):
            by_name[nm] = l['row']

    # ① 상세 라인 = 매핑 코드 합
    for l in lines:
        if l['kind'] != 'detail':
            continue
        cur = pri = 0.0
        for c in l.get('codes') or []:
            a, b = src.get(c, (0.0, 0.0))
            cur += a; pri += b
        man = (manuals.get(str(l['row'])) or {}).get('amount')
        if man:
            cur += float(man)
        vals[l['row']] = [cur, pri]

    # ①-2 순증감(net) 표시 — 순액이 +면 유입 줄, −면 유출 줄에 넣고 반대쪽은 0.
    #      유출 줄에는 다른 유출 항목과 같은 규칙(양수 표기)으로 |순액| 을 넣는다.
    for rule in ((mapping.get('netting') or {}).get(stmt) or []):
        cur = pri = 0.0
        for c in rule.get('plus') or []:
            a, b = src.get(c, (0.0, 0.0)); cur += a; pri += b
        for c in rule.get('minus') or []:
            a, b = src.get(c, (0.0, 0.0)); cur -= a; pri -= b
        ir, orow = rule.get('in_row'), rule.get('out_row')
        if cur >= 0:
            if ir is not None:  vals[ir] = [cur, pri]
            if orow is not None: vals[orow] = [0.0, 0.0]
        else:
            if ir is not None:  vals[ir] = [0.0, 0.0]
            if orow is not None: vals[orow] = [-cur, -pri]

    # ② 현금정산표 특수행 (당기순이익 / 환율변동효과 / 기초·기말현금 …)
    if stmt == 'CF':
        for nm, key in (mapping.get('cash_specials') or {}).items():
            def _val(src_cash, factor):
                r0 = (src_cash or {}).get(key) or {}
                x = float(r0.get('final') or 0)
                if key == 'fx_effect':     # 자동흡수분을 합쳐 항등식 유지
                    x += float(((src_cash or {}).get('fx_plug') or {}).get('final') or 0)
                return x * factor
            # 기초·기말현금은 시점 잔액이라 월할 대상이 아님
            pfac = 1.0 if key in ('cash_begin', 'cash_end') else prior_factor
            if nm in by_name:
                vals[by_name[nm]] = [_val(cash, 1.0), _val(prior_cash, pfac)]

    # ③ 소계 = 자기 아래 하위 라인 합 (다음 동급/상위 라인 전까지)
    def _kids_sum(i):
        base = lines[i]['level']
        cur = pri = 0.0
        for j in range(i + 1, len(lines)):
            if lines[j]['level'] <= base:
                break
            if lines[j]['kind'] != 'detail':
                continue
            v = vals.get(lines[j]['row'])
            if v:
                cur += v[0]; pri += v[1]
        return [cur, pri]

    # CF 번호 소계(1.~4.)는 현금정산표의 섹션 소계(부호 적용값)를 그대로 쓴다.
    #   직접 합산하면 '현금의 유출이 없는 비용등의 가산' 처럼 이름에 '유출'이 들어간
    #   가산 구간의 부호를 잘못 뒤집게 된다. 부호 판단은 현금정산표가 이미 하고 있다.
    # CF 는 모든 라인이 같은 레벨이라 '이름'으로 구간을 나눈다
    def _cf_section_sum(i):
        nm = lines[i]['name']
        is_roman = nm[0] in 'ⅠⅡⅢⅣⅤⅥⅦⅧ'
        cur = pri = 0.0
        for j in range(i + 1, len(lines)):
            n2 = lines[j]['name']
            j_roman = n2[0] in 'ⅠⅡⅢⅣⅤⅥⅦⅧ'
            j_num = bool(re.match(r'^\s*\d+\s*\.', n2))
            if j_roman:
                break
            if is_roman:                       # Ⅰ/Ⅱ/Ⅲ = 하위 번호 소계 합
                if j_num:
                    v = vals.get(lines[j]['row'])
                    if v: cur += v[0]; pri += v[1]
            else:                              # 1./2./3./4. = 그 아래 상세 합
                if j_num:
                    break
                if lines[j]['kind'] == 'detail':
                    v = vals.get(lines[j]['row'])
                    if v: cur += v[0]; pri += v[1]
        # '현금의 유출이 없는 비용등의 가산' 처럼 '유출'만 보고 판단하면 안 되므로
        # '유출액' / '차감' 으로만 차감 구간을 판정한다.
        if not is_roman and any(k in nm for k in ('차감', '유출액')):
            cur, pri = -cur, -pri
        return [cur, pri]

    formulas = (mapping.get('formulas') or {}).get(stmt) or {}
    # 안쪽(번호) → 바깥(로마) 순으로 채우기 위해 역순 처리
    for i in range(len(lines) - 1, -1, -1):
        l = lines[i]
        if l['kind'] != 'subtotal' or l['row'] in vals:
            continue
        if l['name'] in formulas:
            continue                        # ④ 에서 처리
        vals[l['row']] = _cf_section_sum(i) if stmt == 'CF' else _kids_sum(i)

    # ④ 계산식 라인 (자산총계·매출총이익 등) — 참조가 먼저 채워지도록 반복
    for _ in range(6):
        for nm, terms in formulas.items():
            if nm not in by_name:
                continue
            cur = pri = 0.0
            for sign, ref in terms:
                v = vals.get(by_name.get(ref))
                if v is None:
                    continue
                cur += v[0] if sign == '+' else -v[0]
                pri += v[1] if sign == '+' else -v[1]
            vals[by_name[nm]] = [cur, pri]

    out = []
    for l in lines:
        v = vals.get(l['row'], [0.0, 0.0])
        mrec = manuals.get(str(l['row'])) or {}
        man = float(mrec.get('amount') or 0)
        out.append({'row': l['row'], 'level': l['level'], 'name': l['name'],
                    'kind': l['kind'], 'codes': l.get('codes') or [],
                    'added_id': l.get('added_id'),
                    'manual': man, 'memo': mrec.get('memo') or '',
                    'base': v[0] - man,          # 수기조정 전 산출값
                    'cur': v[0], 'pri': v[1]})
    return out


def _report_prior_label(stmt, lab, mode, prior_cash):
    """전기 열 머리말. 기준(동분기/연간)과 표시 가능 여부를 그대로 드러낸다."""
    if mode is None:
        return '전년 자료 없음'
    if stmt == 'CF' and not prior_cash:
        return '전년 동기 자료 없음'
    if mode == 'same':
        return lab[1].replace(' (월할계산)', '')   # 실제 동분기 값이므로 월할 표기 제거
    return lab[1]


def _report_prior_same_quarter(period):
    """'2026-2Q' → '2025-2Q' (등록된 결산기간일 때만)."""
    m = re.match(r'^(\d{4})-(\d)Q$', str(period or ''))
    if not m:
        return None
    p = f'{int(m.group(1))-1}-{m.group(2)}Q'
    return p if _valid_year(p) else None


def _report_prepare_ctx(group_id, period):
    """연결정산표 실행 + 전기(전년 4Q) 값 주입. 여러 표를 만들 때 재사용한다.

    반환: (ctx, prior_period, prior_ctx, mode)  — prior_period 는 못 구했으면 None

    각 행에 두 가지 전기 값을 넣는다.
      prior_final    : 손익·현금흐름 전기 (전년 동분기, 없으면 전년 4Q)
      prior_ye_final : 재무상태표 전기 — 항상 전년말(전년 4Q). 못 구하면 None
    """
    ctx = _compute_group_internal(group_id, period)
    ye_period = _prior_q4_period(period)

    def _finals(p):
        if not p or not _valid_year(p):
            return None, None
        try:
            pc = _compute_group_internal(group_id, p)
        except Exception:
            return None, None
        return pc, {str(r.get('code')): r.get('final')
                    for r in pc['result']['rows'] if r.get('code')}

    # 재무상태표 전기 = 전년말 고정
    ye_ctx, ye_map = _finals(ye_period)
    for r in ctx['result']['rows']:
        r['prior_ye_final'] = (ye_map.get(str(r.get('code') or ''), 0)
                               if ye_map is not None else None)

    # 손익·현금흐름 전기
    # ① 전년 동분기 자료가 있으면 그대로 비교 (가장 정확)
    # ② 없으면 전년 4Q(연간) — 손익은 월할, 현금흐름표는 비교 불가
    for cand, m in ((_report_prior_same_quarter(period), 'same'),
                    (ye_period, 'annual')):
        if cand == ye_period:
            pctx, pmap = ye_ctx, ye_map
        else:
            pctx, pmap = _finals(cand)
        if pmap is None:
            continue
        for r in ctx['result']['rows']:
            r['prior_final'] = pmap.get(str(r.get('code') or ''), 0)
        return ctx, cand, pctx, m
    for r in ctx['result']['rows']:
        r['prior_final'] = 0
    return ctx, None, None, None


def _compute_report_fs(group_id, period, stmt, ctx=None, cash=None, prior_period=None,
                       prior_ctx=None, prior_mode=None):
    """ctx 를 넘길 때 전기 비교까지 화면과 같게 하려면 _report_prepare_ctx 의
    prior_period · prior_ctx · prior_mode 도 함께 넘긴다 (안 넘기면 전기는 월할·CF 비교 없음)."""
    mapping = _load_report_mapping()
    if not mapping:
        raise ValueError('보고서 매핑(report_mapping.json)을 찾을 수 없습니다.')
    if stmt not in ('BS', 'PL', 'CF'):
        raise ValueError('BS / PL / CF 중에서 선택하세요.')
    g = consol_get_group(group_id)
    if not g:
        raise ValueError('존재하지 않는 연결그룹입니다.')
    if ctx is None:
        ctx, prior_period, prior_ctx, prior_mode = _report_prepare_ctx(group_id, period)
    if stmt == 'CF' and cash is None:
        cash = _make_cash_result(ctx, period)
    cash = cash or {}
    ovr = _load_report_overrides()
    lines = _report_merged_lines(mapping, ovr, stmt)
    manuals = (ovr.get('manuals') or {}).get(_report_manual_key(group_id, period, stmt)) or {}
    labels, _p, _q = _report_period_labels(period)
    # PL 은 기간 누적이므로 전년 연간액을 (분기수/4) 로 월할계산
    if prior_mode == 'annual' and stmt == 'PL' and isinstance(_q, int):
        pf = _q / 4.0                    # 손익은 기간 누적이라 월할이 가능
    else:
        pf = 1.0
    # 현금흐름표는 기초·기말이 시점 잔액이라 월할하면 Ⅳ+Ⅴ+Ⅵ=Ⅶ 항등식이 깨진다.
    # 전년 '동분기' 자료가 있을 때만 전기를 채우고, 연간뿐이면 비운다.
    prior_cash = None
    if stmt == 'CF' and prior_mode == 'same' and prior_ctx is not None and prior_period:
        try:
            prior_cash = _make_cash_result(prior_ctx, prior_period)
        except Exception:
            prior_cash = None
    rows = _report_values(ctx, cash, stmt, mapping, lines=lines, manuals=manuals,
                          prior_factor=pf, prior_cash=prior_cash)
    lab = labels['bs'] if stmt == 'BS' else labels['pl']
    entity = (mapping.get('entity_names') or {}).get(g['name']) or f"{g['name']} 및 그 종속기업"
    # 재무상태표 전기는 전년말 고정 — 전년말 연결을 구했는지로 표시 여부를 정한다
    ctx_rows = (ctx.get('result') or {}).get('rows') or []
    if any('prior_ye_final' in r for r in ctx_rows):
        bs_prior_ok = any(r.get('prior_ye_final') is not None for r in ctx_rows)
    else:
        bs_prior_ok = prior_mode is not None
    return {
        'group': g['name'], 'period': period, 'rollup': None, 'prior_period': prior_period,
        'prior_mode': prior_mode, 'prior_cash': bool(prior_cash),
        'bs_prior_ok': bs_prior_ok,
        'stmt': stmt,
        'title': (mapping.get('titles') or {}).get(stmt, stmt),
        'entity': entity,
        'cur_label': lab[0],
        'pri_label': ((lab[1] if bs_prior_ok else '전년말 자료 없음') if stmt == 'BS'
                      else _report_prior_label(stmt, lab, prior_mode, prior_cash)),
        'rows': rows,
        'manual_total': sum(r['manual'] for r in rows if r['kind'] == 'detail'),
        'note': (f'※ 전기 금액은 전년 동기 자료가 없어 전년 연간 금액을 '
                 f'월할계산({_q}/4)한 금액입니다.') if pf != 1.0
                else ('※ 전년 동기 자료가 없어 현금흐름표의 전기는 표시하지 않습니다. '
                      '(기초·기말현금은 시점 잔액이라 월할할 수 없습니다)'
                      if (stmt == 'CF' and not prior_cash) else ''),
    }


@app.route('/report-fs')
@login_required
@require_permission('report.fs')
def report_fs_page():
    """보고용 재무제표 페이지."""
    year = request.args.get('year') or YEARS_DATA.get('default')
    if not _valid_year(year):
        year = YEARS_DATA.get('default')
    return render_template('report_fs.html',
                           year=year, years=YEARS_DATA['years'],
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/report-fs/data')
@login_required
@require_permission('report.fs')
def report_fs_data():
    gid = (request.args.get('group_id') or '').strip()
    period = (request.args.get('year') or '').strip()
    stmt = (request.args.get('stmt') or 'BS').strip().upper()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if not _can_access_group(session.get('username'), gid):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    blocked = _unclosed_json(period)
    if blocked:
        return blocked
    try:
        d = _compute_report_fs(gid, period, stmt)
        d['can_edit'] = _has_permission(session.get('username'), 'report.edit')
        d['provisional'] = not _is_locked(period)
        return jsonify(d)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        return _json_error(e)


@app.route('/report-fs/manual', methods=['POST'])
@login_required
@require_permission('report.edit')
def report_fs_manual_save():
    """수기조정 저장. body: {group_id, year, stmt, edits:{라인키: {amount, memo}}}"""
    d = request.get_json(silent=True) or {}
    gid = str(d.get('group_id') or '').strip()
    period = str(d.get('year') or '').strip()
    stmt = str(d.get('stmt') or '').strip().upper()
    edits = d.get('edits')
    if not _valid_year(period) or stmt not in ('BS', 'PL', 'CF'):
        return jsonify({'error': '잘못된 요청입니다.'}), 400
    if not _can_access_group(session.get('username'), gid):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    if _is_locked(period):
        return jsonify({'error': f'{period} 결산기간은 마감되어 수정할 수 없습니다. '
                                 '상단 결산기간을 확인하세요.'}), 403
    if not isinstance(edits, dict):
        return jsonify({'error': 'edits 형식 오류'}), 400

    ovr = _load_report_overrides()
    key = _report_manual_key(gid, period, stmt)
    cur = (ovr.setdefault('manuals', {}).get(key) or {})
    for k, v in edits.items():
        try:
            amt = float((v or {}).get('amount') or 0)
        except (TypeError, ValueError):
            amt = 0.0
        memo = str((v or {}).get('memo') or '').strip()
        if amt == 0 and not memo:
            cur.pop(str(k), None)
        else:
            cur[str(k)] = {'amount': amt, 'memo': memo,
                           'by': session.get('username'),
                           'at': datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
    if cur:
        ovr['manuals'][key] = cur
    else:
        ovr['manuals'].pop(key, None)
    _save_report_overrides(ovr)
    return jsonify({'ok': True, 'count': len(cur)})


@app.route('/report-fs/line', methods=['POST', 'DELETE'])
@login_required
@require_permission('report.edit')
def report_fs_line_edit():
    """보고 계정 추가/삭제.
    POST   {stmt, after_row, name, level, codes[]}
    DELETE {stmt, id}
    """
    d = request.get_json(silent=True) or {}
    stmt = str(d.get('stmt') or '').strip().upper()
    if stmt not in ('BS', 'PL', 'CF'):
        return jsonify({'error': 'BS/PL/CF 중에서 선택하세요.'}), 400
    ovr = _load_report_overrides()
    arr = ovr.setdefault('lines', {}).setdefault(stmt, [])

    if request.method == 'DELETE':
        lid = str(d.get('id') or '')
        n0 = len(arr)
        ovr['lines'][stmt] = [a for a in arr if str(a.get('id')) != lid]
        if len(ovr['lines'][stmt]) == n0:
            return jsonify({'error': '해당 계정을 찾을 수 없습니다.'}), 404
        _save_report_overrides(ovr)
        return jsonify({'ok': True})

    name = str(d.get('name') or '').strip()
    if not name:
        return jsonify({'error': '계정명을 입력하세요.'}), 400
    codes = [str(c).strip() for c in (d.get('codes') or []) if str(c).strip()]
    if not codes:
        return jsonify({'error': '연결정산표(또는 현금정산표) 계정코드를 1개 이상 지정하세요.'}), 400
    try:
        after = float(d.get('after_row'))
    except (TypeError, ValueError):
        return jsonify({'error': '삽입 위치가 올바르지 않습니다.'}), 400

    # 같은 코드를 두 번 뽑아 쓰지 않도록 방지
    for a in arr:
        dup = set(a.get('codes') or []) & set(codes)
        if dup:
            return jsonify({'error': f'이미 「{a.get("name")}」 에서 사용 중인 코드입니다: '
                                     + ', '.join(sorted(dup))}), 400
    arr.append({'id': uuid.uuid4().hex[:8], 'after_row': after, 'name': name,
                'level': int(d.get('level') or 2), 'codes': codes,
                'by': session.get('username'),
                'at': datetime.now().strftime('%Y-%m-%d %H:%M:%S')})
    _save_report_overrides(ovr)
    return jsonify({'ok': True, 'count': len(arr)})


@app.route('/report-fs/accounts')
@login_required
@require_permission('report.edit')
def report_fs_accounts():
    """계정 추가 화면용 — 선택 가능한 원장 계정 목록(현재 매핑 위치 포함)."""
    gid = (request.args.get('group_id') or '').strip()
    period = (request.args.get('year') or '').strip()
    stmt = (request.args.get('stmt') or 'BS').strip().upper()
    if not _valid_year(period) or stmt not in ('BS', 'PL', 'CF'):
        return jsonify({'error': '잘못된 요청입니다.'}), 400
    if not _can_access_group(session.get('username'), gid):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    try:
        ctx = _compute_group_internal(gid, period)
    except Exception as e:
        return jsonify({'error': str(e)}), 400

    mapping = _load_report_mapping() or {}
    ovr = _load_report_overrides()
    lines = _report_merged_lines(mapping, ovr, stmt)
    where = {}
    for l in lines:
        for c in l.get('codes') or []:
            where[c] = l['name']

    items = []
    if stmt == 'CF':
        cash = _make_cash_result(ctx, period)
        for sec in (cash.get('sections') or []):
            for r in (sec.get('rows') or []):
                c = str(r.get('cf_code') or '')
                if c:
                    items.append({'code': c, 'name': r.get('name') or '',
                                  'amount': float(r.get('final') or 0),
                                  'where': where.get(c, '')})
    else:
        for r in (ctx.get('result') or {}).get('rows') or []:
            if r.get('kind') != 'detail':
                continue
            c = str(r.get('code') or '')
            if c:
                items.append({'code': c, 'name': r.get('name') or '',
                              'amount': float(r.get('final') or 0),
                              'where': where.get(c, '')})
    return jsonify({'accounts': items})


@app.route('/report-fs/verify')
@login_required
@require_permission('report.fs')
def report_fs_verify():
    """재무제표 검증 — 모든 연결그룹에 대해 보고서 총계가
    연결정산표·현금정산표와 일치하는지 확인."""
    period = (request.args.get('year') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    uname = session.get('username')
    TOL = 1.0

    def pick(rows, *prefixes):
        """보고서 라인명이 접두사로 시작하는 첫 행의 당기금액."""
        for pre in prefixes:
            for r in rows:
                if str(r['name']).replace(' ', '').startswith(pre.replace(' ', '')):
                    return float(r['cur'])
        return None

    results = []
    for g in consol_list_groups():
        gid = g.get('id')
        if not _can_access_group(uname, gid):
            continue
        row = {'group_id': gid, 'group': g.get('name'), 'checks': [], 'error': None}
        try:
            ctx, _pp, _pctx, _pm = _report_prepare_ctx(gid, period)
            cash = _make_cash_result(ctx, period)
        except Exception as e:
            row['error'] = str(e)
            results.append(row)
            continue

        C = {str(r.get('code')): float(r.get('final') or 0)
             for r in (ctx.get('result') or {}).get('rows') or [] if r.get('code')}

        def add(stmt, name, rep, base):
            diff = (rep - base) if rep is not None else None
            row['checks'].append({
                'stmt': stmt, 'name': name,
                'report': rep, 'base': base,
                'diff': diff,
                'ok': diff is not None and abs(diff) <= TOL,
            })

        try:
            bs = _compute_report_fs(gid, period, 'BS', ctx=ctx, cash=cash)['rows']
            for nm, code in (('자산총계', '1000000'), ('부채총계', '2000000'), ('자본총계', '3000000')):
                add('BS', nm, pick(bs, nm), C.get(code, 0.0))

            pl = _compute_report_fs(gid, period, 'PL', ctx=ctx, cash=cash)['rows']
            add('PL', '당기순이익',        pick(pl, 'XII.당기순이익', '당기순이익'), C.get('4700004', 0.0))
            add('PL', '지배기업지분순이익', pick(pl, '지배기업지분순이익', '지배지분순이익'), C.get('4900001', 0.0))
            add('PL', '비지배지분순이익',   pick(pl, '비지배지분순이익'), C.get('4900002', 0.0))

            cf = _compute_report_fs(gid, period, 'CF', ctx=ctx, cash=cash)['rows']
            for nm, pre, key in (
                    ('영업활동으로 인한 현금흐름', 'Ⅰ.', 'op_cf'),
                    ('투자활동으로 인한 현금흐름', 'Ⅱ.', 'inv_cf'),
                    ('재무활동으로 인한 현금흐름', 'Ⅲ.', 'fin_cf'),
                    ('현금의 증감',              'Ⅳ.', 'net_cash'),
                    ('기초현금',                'Ⅵ.', 'cash_begin'),
                    ('기말현금',                'Ⅶ.', 'cash_end')):
                add('CF', nm, pick(cf, pre), float((cash.get(key) or {}).get('final') or 0))
        except Exception as e:
            row['error'] = str(e)

        row['ok'] = (not row['error']) and all(c['ok'] for c in row['checks'])
        row['ng'] = sum(1 for c in row['checks'] if not c['ok'])
        results.append(row)

    return jsonify({
        'period': period,
        'groups': results,
        'ok': all(r.get('ok') for r in results) if results else False,
        'ng_groups': sum(1 for r in results if not r.get('ok')),
    })


@app.route('/report-fs/check')
@login_required
@require_permission('report.fs')
def report_fs_check():
    """매핑 점검 — 금액이 있는데 보고서 어디에도 안 붙은 계정, 중복 사용,
    존재하지 않는 코드, 그리고 총계 검산 결과를 한 번에 반환."""
    gid = (request.args.get('group_id') or '').strip()
    period = (request.args.get('year') or '').strip()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if not _can_access_group(session.get('username'), gid):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    mapping = _load_report_mapping()
    if not mapping:
        return jsonify({'error': '보고서 매핑을 찾을 수 없습니다.'}), 400
    try:
        ctx = _compute_group_internal(gid, period)
    except Exception as e:
        return jsonify({'error': str(e)}), 400
    ovr = _load_report_overrides()

    consol = {str(r['code']): (r.get('name') or '', float(r.get('final') or 0), r.get('kind'))
              for r in (ctx.get('result') or {}).get('rows') or [] if r.get('code')}
    cash = _make_cash_result(ctx, period)
    cf = {}
    for sec in (cash.get('sections') or []):
        for row in (sec.get('rows') or []):
            c = str(row.get('cf_code') or '')
            if c:
                cf[c] = (row.get('name') or '', float(row.get('final') or 0))

    owner, missing, dup, unknown = {}, [], [], []
    for stmt in ('BS', 'PL', 'CF'):
        uni = cf if stmt == 'CF' else consol
        for l in _report_merged_lines(mapping, ovr, stmt):
            for c in l.get('codes') or []:
                owner.setdefault((stmt, c), []).append(l['name'])
                if c not in uni:
                    unknown.append({'stmt': stmt, 'code': c, 'line': l['name']})
    for (stmt, c), names in owner.items():
        if len(set(names)) > 1:
            uni = cf if stmt == 'CF' else consol
            dup.append({'stmt': stmt, 'code': c, 'name': (uni.get(c) or ('', 0))[0],
                        'amount': (uni.get(c) or ('', 0))[1], 'lines': sorted(set(names))})

    mapped_cs = {c for (s, c) in owner if s in ('BS', 'PL')}
    for c, (n, v, k) in consol.items():
        if k == 'detail' and abs(v) >= 1 and c not in mapped_cs:
            missing.append({'stmt': 'BS/PL', 'code': c, 'name': n, 'amount': v})
    mapped_cf = {c for (s, c) in owner if s == 'CF'}
    for rule in ((mapping.get('netting') or {}).get('CF') or []):
        mapped_cf |= set(rule.get('plus') or []) | set(rule.get('minus') or [])
    for c, (n, v) in cf.items():
        if abs(v) >= 1 and c not in mapped_cf:
            missing.append({'stmt': 'CF', 'code': c, 'name': n, 'amount': v})
    missing.sort(key=lambda x: -abs(x['amount']))

    # 총계 검산
    checks = []
    for stmt in ('BS', 'PL', 'CF'):
        d = _compute_report_fs(gid, period, stmt)
        V = {}
        for r in d['rows']:
            V.setdefault(r['name'], r['cur'])
        if stmt == 'BS':
            diff = V.get('자산총계', 0) - V.get('부채총계', 0) - V.get('자본총계', 0)
            checks.append({'name': 'BS 대차 (자산 = 부채 + 자본)', 'diff': diff})
            for nm, code in (('자산총계', '1000000'), ('부채총계', '2000000'), ('자본총계', '3000000')):
                checks.append({'name': f'{nm} = 연결정산표',
                               'diff': V.get(nm, 0) - (consol.get(code) or ('', 0, ''))[1]})
        elif stmt == 'PL':
            for nm, code in (('Ⅰ.매출액', '4100000'), ('Ⅴ.영업이익', '4700002'),
                             ('XII.당기순이익', '4700004')):
                checks.append({'name': f'{nm} = 연결정산표',
                               'diff': V.get(nm, 0) - (consol.get(code) or ('', 0, ''))[1]})
        else:
            lhs = (V.get('Ⅳ. 현금의 증가(감소) (Ⅰ+Ⅱ+Ⅲ)', 0) + V.get('Ⅴ. 환율변동효과', 0)
                   + V.get('연결범위변동', 0) + V.get('Ⅵ. 기초의현금', 0))
            checks.append({'name': 'CF 항등식 (Ⅳ+Ⅴ+연결범위변동+Ⅵ = Ⅶ)',
                           'diff': lhs - V.get('Ⅶ. 기말의현금', 0)})

    return jsonify({'group_id': gid, 'period': period,
                    'missing': missing, 'dup': dup, 'unknown': unknown,
                    'checks': checks,
                    'ok': not missing and not dup and all(abs(c['diff']) < 1 for c in checks)})


@app.route('/report-fs/excel')
@login_required
@require_permission('report.fs')
def report_fs_excel():
    gid = (request.args.get('group_id') or '').strip()
    period = (request.args.get('year') or '').strip()
    stmt = (request.args.get('stmt') or 'BS').strip().upper()
    if not _valid_year(period):
        return jsonify({'error': '유효한 결산기간을 선택해주세요.'}), 400
    if not _can_access_group(session.get('username'), gid):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    blocked = _unclosed_file(period)
    if blocked:
        return blocked
    try:
        d = _compute_report_fs(gid, period, stmt)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400

    from openpyxl import Workbook as _WB
    from openpyxl.styles import Font as _F, Alignment as _A, Border as _B, Side as _S
    wb = _WB(); ws = wb.active; ws.title = stmt
    thin = _S(style='thin', color='BFBFBF')
    ws['B1'] = d['title']; ws['B1'].font = _F(bold=True, size=15, name='맑은 고딕')
    ws['B3'] = f"당기 : {d['cur_label']}"
    ws['B4'] = f"전기 : {d['pri_label']}"
    ws['B6'] = d['entity']
    ws['E6'] = '(단위 : 원)'; ws['E6'].alignment = _A(horizontal='right')
    for r in (3, 4, 6):
        ws.cell(r, 2).font = _F(size=10, name='맑은 고딕')
    hdr = ['과                      목', '당기', '전기']
    for i, h in enumerate(hdr, 2):
        c = ws.cell(8, i if i == 2 else i + 1, h)
        c.font = _F(bold=True, size=10, name='맑은 고딕')
        c.alignment = _A(horizontal='center')
        c.border = _B(top=thin, bottom=thin)
    hide_zero = (request.args.get('hide_zero') or '').lower() in ('1', 'true', 'yes', 'on')
    rr = 9
    for row in d['rows']:
        # 값 0 라인 숨기기 — 상세 라인만 대상 (소계·총계·표제는 항상 출력)
        if (hide_zero and row['kind'] == 'detail'
                and abs(row['cur']) < 0.5 and abs(row['pri']) < 0.5):
            continue
        indent = '    ' * int(row['level'])
        c = ws.cell(rr, 2, indent + row['name'])
        bold = row['kind'] in ('subtotal', 'header')
        c.font = _F(bold=bold, size=10, name='맑은 고딕')
        for col, key in ((4, 'cur'), (5, 'pri')):
            v = 0 if row['kind'] == 'header' else row[key]
            cc = ws.cell(rr, col, v if abs(v) >= 0.5 else None)
            cc.number_format = '#,##0;(#,##0);"-"' if row['kind'] != 'header' else 'General'
            cc.font = _F(bold=bold, size=10, name='맑은 고딕')
        rr += 1
    if d.get('note'):
        nc = ws.cell(rr + 1, 2, d['note'])
        nc.font = _F(size=9, name='맑은 고딕', color='6C757D')
    ws.column_dimensions['B'].width = 44
    ws.column_dimensions['C'].width = 2
    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 22
    ws.freeze_panes = 'B9'
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    safe = re.sub(r'[\\/:*?"<>|]', '_', f"{d['group']}_{period}")
    return send_file(buf, as_attachment=True,
                     download_name=f'연결{stmt}_{safe}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ─────────────────────────────────────────────────────────────────────────────
# 현금정산표 (연결정산표 패턴 미러링, CF 시트 기반)
# ─────────────────────────────────────────────────────────────────────────────
CASH_MANUAL_PATH = Path('cash_worksheet_manuals.json')
# 현금정산표 ↔ 연결정산표 비교 대상 계정 리스트
CF_COMPARE_XLSX_PATHS = [
    Path(r'C:/연결시스템(26.1분기)/현표비교계정.xlsx'),
    Path('현표비교계정.xlsx'),
]
# 비교 계정 목록의 배포본. *.xlsx 는 gitignore 대상이라 위 엑셀은 운영 서버로
# 배포되지 않는다(→ 서버에서 연결정산표 비교값이 통째로 비었음). 엑셀이 있으면
# 엑셀을 읽고 이 JSON을 자동 동기화하며, 엑셀이 없는 서버에서는 JSON을 사용한다.
CF_COMPARE_CODES_JSON = Path('cf_compare_codes.json')


def _inject_consol_compare(cf_result, ctx):
    """cf_result의 각 detail 행에 연결정산표 비교값/차이를 주입.

    - 현표비교계정.xlsx의 코드만 대상
    - row['consol_value']  : 연결정산표 detail row의 final
    - row['consol_diff']   : cf row final − consol_value
    - row['has_compare']   : True
    cf_result['compare_codes'] 에 비교 코드 dict 저장.
    """
    compare = _cf_load_compare_codes()
    if not compare:
        cf_result['compare_codes'] = {}
        return
    # 연결정산표 detail 행 조회 index
    consol_by_code = {}
    for row in (ctx.get('result') or {}).get('rows') or []:
        code = str(row.get('code') or '')
        if code and row.get('kind') == 'detail':
            consol_by_code[code] = float(row.get('final') or 0)

    for sec in cf_result.get('sections', []):
        for row in sec.get('rows', []):
            code = str(row.get('cf_code') or '')
            if code in compare:
                cv = consol_by_code.get(code)
                row['has_compare']  = True
                row['consol_value'] = cv if cv is not None else 0.0
                row['consol_diff']  = float(row.get('final') or 0) - (cv if cv is not None else 0.0)
                row['consol_available'] = cv is not None

    cf_result['compare_codes'] = compare


def _cf_load_compare_codes():
    """비교 대상 코드 → 계정명 dict 반환.

    ① 현표비교계정.xlsx 가 있으면 엑셀을 읽고, 내용이 바뀌었으면
       cf_compare_codes.json 에 자동 반영(커밋하면 서버에도 배포됨).
    ② 엑셀이 없으면(운영 서버) cf_compare_codes.json 을 사용.
    둘 다 없으면 빈 dict.
    """
    out = {}
    for p in CF_COMPARE_XLSX_PATHS:
        if not p.exists():
            continue
        try:
            from openpyxl import load_workbook as _lw
            wb = _lw(str(p), data_only=True, read_only=True)
            ws = wb.active
            for row in ws.iter_rows(values_only=True):
                if not row or row[0] in (None, ''):
                    continue
                code = str(row[0]).strip()
                # 헤더 행 스킵
                if not (code and (code[0].isdigit() or code.upper().startswith('CF'))):
                    continue
                name = (row[1] if len(row) > 1 else '') or ''
                out[code] = str(name).strip()
            wb.close()
            break  # 첫 번째 존재하는 파일만
        except Exception:
            continue

    if out:
        # 엑셀 내용이 바뀌었으면 배포본 JSON 갱신 (개발 PC에서만 발생)
        try:
            cur = {}
            if CF_COMPARE_CODES_JSON.exists():
                with open(CF_COMPARE_CODES_JSON, encoding='utf-8') as f:
                    cur = json.load(f) or {}
            if cur != out:
                _atomic_write_json(CF_COMPARE_CODES_JSON, out)
        except Exception:
            pass
        return out

    # 엑셀이 없는 환경(운영 서버) — 배포된 JSON 사용
    try:
        if CF_COMPARE_CODES_JSON.exists():
            with open(CF_COMPARE_CODES_JSON, encoding='utf-8') as f:
                data = json.load(f)
            if isinstance(data, dict):
                return {str(k): str(v or '') for k, v in data.items()}
    except (json.JSONDecodeError, OSError):
        pass
    return out


def _cf_load_manuals():
    if not CASH_MANUAL_PATH.exists():
        return {}
    try:
        with open(CASH_MANUAL_PATH, encoding='utf-8') as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError):
        return {}


def _cf_save_manuals(data):
    with open(CASH_MANUAL_PATH, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _cf_get_manuals(group_id, period):
    """{cf_code: amount} dict 반환. 없으면 빈 dict."""
    key = f'{group_id}__{period}'
    return (_cf_load_manuals().get(key) or {}).get('manuals') or {}


def _cf_get_comments(group_id, period):
    """{cf_code: text} dict 반환. 없으면 빈 dict."""
    key = f'{group_id}__{period}'
    return (_cf_load_manuals().get(key) or {}).get('comments') or {}


def _cf_get_roundings(group_id, period):
    """{cf_code: amount} dict 반환 — Q컬럼 단수조정. 없으면 빈 dict."""
    key = f'{group_id}__{period}'
    return (_cf_load_manuals().get(key) or {}).get('roundings') or {}


# 기초현금 수기조정(L) 허용 연도 — 시스템 첫 결산연도(2025년 말)는 청산된 회사의 패키지가
# 없어 패키지 기초현금 합계가 실제 기초현금과 맞지 않는다. 그 해에만 기초현금을 수기로 보정한다.
CASH_BEGIN_MANUAL_YEAR = '2025'


def _cash_begin_manual_allowed(period):
    return str(period or '').startswith(f'{CASH_BEGIN_MANUAL_YEAR}-')


def _is_cash_begin_key(code):
    """현금정산표 Ⅵ.기초의현금 라벨 행 키 (예: 'LBL::Ⅵ. 기초의현금')."""
    k = str(code or '')
    return k.startswith('LBL::') and ('기초의현금' in k or '기초현금' in k)


def _cf_set_manuals(group_id, period, manuals, username,
                    comments=None, roundings=None):
    """manuals = {cf_code: number}, comments = {cf_code: text},
    roundings = {cf_code: number} 저장.
    comments/roundings=None이면 기존값 보존.
    """
    key = f'{group_id}__{period}'
    data = _cf_load_manuals()
    prev = data.get(key) or {}
    if comments is None:
        comments_out = prev.get('comments') or {}
    else:
        comments_out = {str(k): str(v).strip() for k, v in (comments or {}).items()
                        if str(v or '').strip()}
    if roundings is None:
        roundings_out = prev.get('roundings') or {}
    else:
        roundings_out = {str(k): float(v or 0) for k, v in (roundings or {}).items()
                         if float(v or 0) != 0}
    data[key] = {
        'group_id': group_id,
        'period': period,
        'manuals': {str(k): float(v or 0) for k, v in (manuals or {}).items()},
        'comments':  comments_out,
        'roundings': roundings_out,
        'updated_by': username,
        'updated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
    }
    _cf_save_manuals(data)
    return data[key]


@app.route('/cash-worksheet')
@login_required
def cash_worksheet_index():
    """현금정산표 메인 페이지."""
    year = request.args.get('year') or YEARS_DATA.get('default')
    if not _valid_year(year):
        year = YEARS_DATA.get('default')
    return render_template('cash_worksheet.html',
                           year=year,
                           years=YEARS_DATA['years'],
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')),
                           etc_noncash_codes=sorted(CF_ETC_NONCASH_CODES),
                           capital_watch_codes=sorted(CF_CAPITAL_WATCH_CODES))


@app.route('/cash-worksheet/compute/<group_id>/<period>', methods=['POST'])
@login_required
@require_permission('cash.compute')
def cash_worksheet_compute(group_id, period):
    """그룹별 현금정산표 계산. consolidation_compute()와 동일한 ctx 사용."""
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    g = consol_get_group(group_id)
    if not g:
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403

    try:
        ctx = _compute_group_internal(group_id, period)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400

    agg = ctx['agg']
    # 현금정산표용 companies는 직접 회사만 (rollup은 cf_compute에서 별도 컬럼으로 추가).
    # ctx['result']['companies']는 이미 rollup이 합쳐진 확장 리스트라 사용 금지.
    companies = list(agg.get('companies') or [])
    adj_entries   = ctx['adjustment_entries']
    inter_entries = ctx['intercompany_entries']
    bridge_entries = ctx['bridge_entries']
    effective_adj = adj_entries + bridge_entries

    # 전기(전년 4Q) 내부거래 분개 — BS 잔액 차분 산출용
    prior_period = cf_prior_year_4q(period)
    prior_inter_entries = []
    if prior_period:
        prior_rec = consol_get_journal(group_id, prior_period) or {}
        prior_inter_entries = prior_rec.get('intercompany_entries') or []

    manuals  = _cf_get_manuals(group_id, period)
    comments = _cf_get_comments(group_id, period)
    roundings = _cf_get_roundings(group_id, period)

    # 연결정산표 최종 NI 추출 — 4700004 당기순이익 행의 final.
    # 4700004는 PL 합계 formula 행 (= 매출 - 매출원가 + ... - 법인세). detail이 아님.
    # NI 행을 plug 보정해서 현금정산표 최종 NI = 연결정산표 최종 NI 가 되도록 사용.
    target_final_ni = None
    try:
        for row in (ctx['result'] or {}).get('rows') or []:
            if str(row.get('code') or '') == '4700004':
                target_final_ni = float(row.get('final') or 0)
                break
    except Exception:
        target_final_ni = None

    # 글로벌세아 그룹 전용 — CF1/CF2/CF3 연결범위회사 대여금/차입금 자금조정
    # ctx['agg']는 직접 회사만 합산되어 sub group(상역 등) 회사가 빠지므로
    # 모든 leaf 회사를 다시 모아 별도 aggregate 후 계산.
    fund_adj = (_compute_global_sae_fund_adj(group_id, period)
                if g.get('name') == '글로벌세아' else None)

    try:
        cf_result = cf_compute(agg, effective_adj, inter_entries, companies,
                               manual_adjustments=manuals,
                               rounding_adjustments=roundings,
                               prior_inter_entries=prior_inter_entries,
                               target_final_ni=target_final_ni,
                               rollups=(ctx.get('rollups') or None),
                               fund_adjustments=fund_adj)
    except Exception as e:
        return _json_error(e)

    # 연결정산표 비교 컬럼 주입 (현표비교계정.xlsx의 코드만)
    _inject_consol_compare(cf_result, ctx)

    # 엑셀 저장
    try:
        safe_name = re.sub(r'[\\/:*?"<>|]', '_', g['name'])
        out_name = f'현금정산_{safe_name}_{period}.xlsx'
        out_path = RESULTS_DIR / out_name
        cf_write_excel(cf_result, g['name'], period, str(out_path))
        download_url = url_for('download_result', filename=out_name)
    except Exception as e:
        out_name = None
        download_url = None
        cf_result['_excel_error'] = str(e)

    return jsonify({
        'ok': True,
        'group': g,
        'period': period,
        'prior_period': prior_period,
        'prior_intercompany_count': len(prior_inter_entries),
        'result': cf_result,
        'adjustment_count': len(adj_entries),
        'intercompany_count': len(inter_entries),
        'bridge_count': len(bridge_entries),
        'manuals': manuals,
        'comments': comments,
        'roundings': roundings,
        'begin_manual_allowed': _cash_begin_manual_allowed(period),
        'target_final_ni': target_final_ni,
        'file': out_name,
        'download_url': download_url,
    })


# ─────────────────────────────────────────────────────────────────────────────
# 시계열 분석 (연도별 핵심지표) — 연결그룹 "글로벌세아" 전용 기본 표시
# ─────────────────────────────────────────────────────────────────────────────

# 손익 항목 연환산 계수: 분기 손익은 연초누적(YTD)으로 저장되므로
# 연환산 = YTD ÷ 경과분기수 × 4  (1Q→×4, 2Q→×2, 3Q→×1.33, 4Q→×1)
# 시계열 분석 — 선택 가능한 시작 결산기간 하한 (2025년 4분기부터)
# 시계열 분석 최소 시작 분기
TS_START_MIN = '2025-4Q'


def _ts_period_to_idx(p):
    """'2025-4Q' → 절대 분기 인덱스(2025*4 + (4-1)). 형식 오류 시 None."""
    m = PERIOD_RE.match(p or '')
    if not m:
        return None
    y, q = int(m.group(1)), int(m.group(2))
    return y * 4 + (q - 1)


def _ts_idx_to_period(idx):
    """절대 분기 인덱스 → '2025-4Q'."""
    y, q0 = divmod(idx, 4)
    return f'{y}-{q0 + 1}Q'


def _ts_quarter_options():
    """선택 가능한 분기 목록(오름차순). 2025-4Q부터 최신 결산기간까지."""
    start = _ts_period_to_idx(TS_START_MIN)
    maxp = start
    for y in YEARS_DATA.get('years') or []:
        i = _ts_period_to_idx(y)
        if i is not None and i > maxp:
            maxp = i
    return [_ts_idx_to_period(i) for i in range(start, maxp + 1)]


def _ts_annualize_factor(period):
    try:
        q = int(str(period).split('-')[1].lower().replace('q', '').strip())
    except Exception:
        return 1.0
    return (4.0 / q) if q else 1.0


# 현금정산표(cf_compute) 결과에서 상각비 합계(연환산 전) 추출.
#   감가상각비(4300301/5300301) + 무형자산상각비(4300302)
#   + 사용권자산상각비(4300303/5300303)
# cash_worksheet_compute() 와 동일한 입력으로 계산.
_TS_AMORT_CODES = {'4300301', '5300301', '4300302', '4300303', '5300303'}

def _ts_amort_from_cf(ctx, group_id, period):
    try:
        g = consol_get_group(group_id) or {}
        agg = ctx['agg']
        companies = list(agg.get('companies') or [])
        effective_adj = ctx['adjustment_entries'] + ctx['bridge_entries']
        inter_entries = ctx['intercompany_entries']

        prior_period = cf_prior_year_4q(period)
        prior_inter_entries = []
        if prior_period:
            prior_rec = consol_get_journal(group_id, prior_period) or {}
            prior_inter_entries = prior_rec.get('intercompany_entries') or []

        manuals   = _cf_get_manuals(group_id, period)
        roundings = _cf_get_roundings(group_id, period)

        target_final_ni = None
        for row in (ctx['result'] or {}).get('rows') or []:
            if str(row.get('code') or '') == '4700004':
                target_final_ni = float(row.get('final') or 0)
                break

        fund_adj = (_compute_global_sae_fund_adj(group_id, period)
                    if g.get('name') == '글로벌세아' else None)

        cf_result = cf_compute(agg, effective_adj, inter_entries, companies,
                               manual_adjustments=manuals,
                               rounding_adjustments=roundings,
                               prior_inter_entries=prior_inter_entries,
                               target_final_ni=target_final_ni,
                               rollups=(ctx.get('rollups') or None),
                               fund_adjustments=fund_adj)
    except Exception:
        return 0.0

    total = 0.0
    for section in (cf_result.get('sections') or []):
        for row in (section.get('rows') or []):
            if str(row.get('cf_code') or '') in _TS_AMORT_CODES:
                total += float(row.get('final') or 0)
    return total


_TS_DEBT_CODES = ['2100201', '2100202', '2100203', '2100204', '2100205',
                  '2100301', '2100391', '2200101', '2200201', '2200291']

def _ts_compute_period(group_id, period):
    """해당 기간의 연결 raw 수치(연환산 전) 반환. 패키지 데이터가 없으면 None."""
    try:
        ctx = _compute_group_internal(group_id, period)
    except (ValueError, RuntimeError):
        return None
    if not (ctx.get('files') or []):
        return None

    rows = (ctx.get('result') or {}).get('rows') or []
    rbc = {str(r.get('code')): r for r in rows if r.get('code')}

    def fin(code):
        return float((rbc.get(code) or {}).get('final') or 0)

    return {
        'sales':      fin('4100000'),  # 매출액
        'op':         fin('4700002'),  # 영업이익
        'ni':         fin('4700004'),  # 당기순이익
        'interest':   fin('4500201'),  # 이자비용
        'cash':       fin('1110101'),  # 현금및현금성자산
        'assets':     fin('1000000'),  # 총자산
        'liab':       fin('2000000'),  # 총부채
        'equity':     fin('3000000'),  # 총자본
        'debt_total': sum(fin(c) for c in _TS_DEBT_CODES),  # 총차입금
        'amort':      _ts_amort_from_cf(ctx, group_id, period),  # 상각비(현금정산표)
    }


def _ts_build_column(period, raw, factor):
    m = PERIOD_RE.match(period or '')
    if m:
        year = int(m.group(1))
        q = int(m.group(2))
        label = f"{str(year)[2:]}년 {q}Q"
    else:
        year = 0
        label = period or ''
    if not raw:
        return {'year': year, 'label': label, 'period': period,
                'has_data': False, 'metrics': {}}

    f = factor
    sales    = raw['sales'] * f
    op       = raw['op'] * f
    amort    = raw['amort'] * f
    ni       = raw['ni'] * f
    interest = raw['interest'] * f
    ebitda   = op + amort

    debt   = raw['debt_total']           # BS — 연환산 안 함
    cash   = raw['cash']
    assets = raw['assets']
    liab   = raw['liab']
    equity = raw['equity']

    return {
        'year': year, 'label': label, 'period': period, 'has_data': True,
        'metrics': {
            'sales':       sales,
            'op':          op,
            'op_margin':   (op / sales) if sales else None,           # 영업이익률
            'amort':       amort,
            'ni':          ni,
            'ebitda':      ebitda,
            'debt_total':  debt,
            'cash':        cash,
            'net_debt':    debt - cash,
            'interest':    interest,
            'assets':      assets,
            'liab':        liab,
            'equity':      equity,
            'debt_ratio':  (liab / equity) if equity else None,        # 부채비율
            'icr':         (ebitda / abs(interest)) if interest else None,  # 이자보상비율
        },
    }


# 시계열 표 행 정의 — 화면(timeseries.html ROWS)과 동일 순서.
#   kind: 'amt'(억원), 'pct'(부채비율 %), 'x'(이자보상비율 배)
_TS_EXCEL_ROWS = [
    ('sales',      '매출액',          'amt'),
    ('op',         '영업이익',        'amt'),
    ('op_margin',  '영업이익률(%)',   'pct'),
    ('amort',      '상각비',          'amt'),
    ('ni',         '당기순이익',      'amt'),
    ('ebitda',     'EBITDA',          'amt'),
    ('debt_total', '총차입금',        'amt'),
    ('cash',       '현금성자산',      'amt'),
    ('net_debt',   'Net Debt',        'amt'),
    ('interest',   '이자비용',        'amt'),
    ('assets',     '총자산',          'amt'),
    ('liab',       '총부채',          'amt'),
    ('equity',     '총자본',          'amt'),
    ('debt_ratio', '부채비율(%)',     'pct'),
    ('icr',        '이자보상비율(배)', 'x'),
]


def _ts_resolve_range(start, end):
    """시작/종료 결산기간 문자열 → (s_idx, e_idx) 또는 (None, 오류메시지).

    - start 미지정 시 TS_START_MIN, end 미지정 시 start 로 보정.
    - start 가 2025-4Q 이전이면 2025-4Q 로 끌어올림.
    """
    min_idx = _ts_period_to_idx(TS_START_MIN)
    s_idx = _ts_period_to_idx(start) if start else min_idx
    e_idx = _ts_period_to_idx(end) if end else s_idx
    if s_idx is None or e_idx is None:
        return None, '기간 형식 오류'
    if s_idx < min_idx:
        s_idx = min_idx
    if e_idx < s_idx:
        return None, '종료 결산기간이 시작 결산기간보다 빠릅니다.'
    if e_idx - s_idx > 40:
        return None, '한 번에 조회 가능한 기간은 최대 40분기입니다.'
    return (s_idx, e_idx), None


def _ts_columns_for_range(group_id, s_idx, e_idx, excluded=None):
    """s_idx~e_idx 분기별 시계열 컬럼 리스트.

    마감 전 분기는 잠정치 조회 권한이 없으면 빼고(excluded 에 기록),
    권한이 있으면 포함하되 provisional 표시를 단다.
    """
    cols = []
    for idx in range(s_idx, e_idx + 1):
        col_period = _ts_idx_to_period(idx)
        status = _unclosed_status(col_period)
        if status == 'blocked':
            if excluded is not None:
                excluded.append(col_period)
            continue
        raw = _ts_compute_period(group_id, col_period)
        col = _ts_build_column(col_period, raw, _ts_annualize_factor(col_period))
        if status == 'provisional' and isinstance(col, dict):
            col['provisional'] = True
        cols.append(col)
    return cols


@app.route('/timeseries')
@login_required
def timeseries_index():
    """시계열 분석 페이지. 기본 대상 연결그룹 = 글로벌세아."""
    target = None
    for grp in consol_list_groups():
        if (grp.get('name') or '').strip() == '글로벌세아':
            target = grp
            break
    options = _ts_quarter_options()  # 오름차순, 2025-4Q부터 최신까지
    default_start = TS_START_MIN
    default_end = options[-1] if options else TS_START_MIN
    return render_template('timeseries.html',
                           options=options,
                           default_start=default_start, default_end=default_end,
                           group_id=(target or {}).get('id', ''),
                           group_name=(target or {}).get('name', '글로벌세아'),
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/timeseries/<group_id>/data')
@login_required
def timeseries_data(group_id):
    """시작~종료 결산기간 사이의 분기별 시계열 데이터.

    query: start=2025-4Q, end=2026-1Q (둘 다 매분기 단위)
    하위호환: period 단일값이 오면 start=end=period 로 처리.
    """
    start = (request.args.get('start') or '').strip()
    end   = (request.args.get('end') or '').strip()
    if not start and not end:
        period = (request.args.get('period') or '').strip()
        start = end = period

    rng, err = _ts_resolve_range(start, end)
    if err:
        return jsonify({'error': err}), 400
    s_idx, e_idx = rng

    g = consol_get_group(group_id)
    if not g:
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403

    excluded = []
    columns = _ts_columns_for_range(group_id, s_idx, e_idx, excluded)

    return jsonify({'ok': True, 'group': g,
                    'start': _ts_idx_to_period(s_idx), 'end': _ts_idx_to_period(e_idx),
                    'columns': columns,
                    'excluded_unclosed': excluded,
                    'unclosed_message': UNCLOSED_MSG})


@app.route('/timeseries/<group_id>/download')
@login_required
def timeseries_download(group_id):
    """시작~종료 결산기간 시계열 표를 엑셀(.xlsx)로 다운로드.

    query: start=2025-4Q, end=2026-1Q (화면과 동일한 분기 컬럼/행)
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    start = (request.args.get('start') or '').strip()
    end   = (request.args.get('end') or '').strip()
    rng, err = _ts_resolve_range(start, end)
    if err:
        return jsonify({'error': err}), 400
    s_idx, e_idx = rng

    g = consol_get_group(group_id)
    if not g:
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403

    excluded = []
    columns = _ts_columns_for_range(group_id, s_idx, e_idx, excluded)
    if not columns:
        return f'선택한 기간은 {UNCLOSED_MSG}', 403

    wb = Workbook()
    ws = wb.active
    ws.title = '시계열분석'

    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', fgColor='1F3864')
    label_fill  = PatternFill('solid', fgColor='EBF0FA')
    bold = Font(bold=True)
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    right  = Alignment(horizontal='right', vertical='center')
    thin = Side(style='thin', color='D0D7E2')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ncol = 1 + len(columns)

    # 1행: 제목, 2행: 단위
    ws.cell(1, 1).value = (f"{g['name']} 시계열 분석  "
                           f"({_ts_idx_to_period(s_idx)} ~ {_ts_idx_to_period(e_idx)})")
    ws.cell(1, 1).font = Font(bold=True, size=13)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.cell(2, 1).value = '단위: 억원 (비율 제외) · 분기 결산의 손익 항목은 연환산'
    ws.cell(2, 1).font = Font(size=9, italic=True, color='888888')
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)

    # 4행: 헤더 (구분 + 분기별 라벨/기간)
    hr = 4
    hc = ws.cell(hr, 1)
    hc.value = '구분'
    hc.font = header_font; hc.fill = header_fill; hc.alignment = center; hc.border = border
    for j, col in enumerate(columns, start=2):
        sub = col['period'] if col.get('has_data') else f"{col['period']} (데이터 없음)"
        cell = ws.cell(hr, j)
        cell.value = f"{col['label']}\n{sub}"
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = center; cell.border = border

    # 데이터 행
    r = hr + 1
    for key, label, kind in _TS_EXCEL_ROWS:
        lc = ws.cell(r, 1)
        lc.value = label; lc.font = bold; lc.fill = label_fill; lc.border = border
        for j, col in enumerate(columns, start=2):
            cell = ws.cell(r, j)
            cell.border = border; cell.alignment = right
            v = (col.get('metrics') or {}).get(key) if col.get('has_data') else None
            if v is None:
                continue
            if kind == 'amt':
                cell.value = round(float(v) / 1e8, 1)
                cell.number_format = '#,##0.0'
            elif kind == 'pct':
                cell.value = round(float(v) * 100, 1)
                cell.number_format = '#,##0.0"%"'
            elif kind == 'x':
                cell.value = round(float(v), 2)
                cell.number_format = '#,##0.00"배"'
        r += 1

    ws.column_dimensions['A'].width = 16
    for j in range(2, ncol + 1):
        ws.column_dimensions[get_column_letter(j)].width = 13
    ws.row_dimensions[hr].height = 32
    ws.freeze_panes = 'B5'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    safe = re.sub(r'[\\/:*?"<>|]', '_', g['name'])
    fname = (f"시계열분석_{safe}_"
             f"{_ts_idx_to_period(s_idx)}_{_ts_idx_to_period(e_idx)}.xlsx")
    return send_file(
        buf, as_attachment=True, download_name=fname,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/cash-worksheet/download-excel/<group_id>/<period>', methods=['GET'])
@login_required
@require_permission('cash.compute')
def cash_worksheet_download_excel(group_id, period):
    """현금정산표 엑셀 다운로드 — hide_zero 옵션 적용해 즉석 생성.

    GET query: hide_zero=1/true → 값 모두 0인 detail 행 제외
    """
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    g = consol_get_group(group_id)
    if not g:
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403

    hide_zero = (request.args.get('hide_zero') or '').lower() in ('1', 'true', 'yes', 'on')

    try:
        ctx = _compute_group_internal(group_id, period)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400

    agg = ctx['agg']
    # 현금정산표용 companies는 직접 회사만 (rollup은 cf_compute에서 별도 컬럼으로 추가).
    # ctx['result']['companies']는 이미 rollup이 합쳐진 확장 리스트라 사용 금지.
    companies = list(agg.get('companies') or [])
    adj_entries   = ctx['adjustment_entries']
    inter_entries = ctx['intercompany_entries']
    bridge_entries = ctx['bridge_entries']
    effective_adj = adj_entries + bridge_entries

    prior_period = cf_prior_year_4q(period)
    prior_inter_entries = []
    if prior_period:
        prior_rec = consol_get_journal(group_id, prior_period) or {}
        prior_inter_entries = prior_rec.get('intercompany_entries') or []

    manuals   = _cf_get_manuals(group_id, period)
    roundings = _cf_get_roundings(group_id, period)

    target_final_ni = None
    try:
        for row in (ctx['result'] or {}).get('rows') or []:
            if str(row.get('code') or '') == '4700004':
                target_final_ni = float(row.get('final') or 0)
                break
    except Exception:
        target_final_ni = None

    # 글로벌세아 그룹 전용 — CF1/CF2/CF3 연결범위회사 대여금/차입금 자금조정
    # ctx['agg']는 직접 회사만 합산되어 sub group(상역 등) 회사가 빠지므로
    # 모든 leaf 회사를 다시 모아 별도 aggregate 후 계산.
    fund_adj = (_compute_global_sae_fund_adj(group_id, period)
                if g.get('name') == '글로벌세아' else None)

    try:
        cf_result = cf_compute(agg, effective_adj, inter_entries, companies,
                               manual_adjustments=manuals,
                               rounding_adjustments=roundings,
                               prior_inter_entries=prior_inter_entries,
                               target_final_ni=target_final_ni,
                               rollups=(ctx.get('rollups') or None),
                               fund_adjustments=fund_adj)
    except Exception as e:
        return _json_error(e)

    # 연결정산표 비교 컬럼 주입
    _inject_consol_compare(cf_result, ctx)

    try:
        bio = cf_write_excel(cf_result, g['name'], period, None, hide_zero=hide_zero)
    except Exception as e:
        return _json_error(e)

    safe_name = re.sub(r'[\\/:*?"<>|]', '_', g['name'])
    suffix = '_compact' if hide_zero else ''
    out_name = f'현금정산_{safe_name}_{period}{suffix}.xlsx'
    return send_file(
        bio,
        as_attachment=True,
        download_name=out_name,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


@app.route('/cash-worksheet/manual/<group_id>/<period>', methods=['GET'])
@login_required
@require_permission('cash.compute')
def cash_worksheet_manual_get(group_id, period):
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '권한이 없습니다.'}), 403
    return jsonify({
        'manuals':   _cf_get_manuals(group_id, period),
        'comments':  _cf_get_comments(group_id, period),
        'roundings': _cf_get_roundings(group_id, period),
    })


def _consol_cash_final(group_id, period, code='1110101'):
    """연결정산표 detail 행(현금및현금등가물)의 final 값. 실패 시 None."""
    try:
        ctx = _compute_group_internal(group_id, period)
    except Exception:
        return None
    for row in (ctx.get('result') or {}).get('rows') or []:
        if str(row.get('code') or '') == code and row.get('kind') == 'detail':
            return float(row.get('final') or 0)
    return None


@app.route('/cash-worksheet/validate/<group_id>/<period>', methods=['GET'])
@login_required
@require_permission('cash.compute')
def cash_worksheet_validate(group_id, period):
    """현금정산표 3가지 검증:
      1) 현금증감(Ⅳ) + 환율변동효과(Ⅴ) + 연결범위변동 + 기초현금(Ⅵ) = 기말현금(Ⅶ)
      2) 기초현금(Ⅵ) = 전년 4Q 연결정산표 1110101 (현금및현금등가물)
      3) 기말현금(Ⅶ) = 당기   연결정산표 1110101 (현금및현금등가물)
    """
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    g = consol_get_group(group_id)
    if not g:
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403

    # 현금정산표 재계산 (compute 엔드포인트와 동일 흐름)
    try:
        ctx = _compute_group_internal(group_id, period)
    except (ValueError, RuntimeError) as e:
        return jsonify({'error': str(e)}), 400

    agg = ctx['agg']
    # 현금정산표용 companies는 직접 회사만 (rollup은 cf_compute에서 별도 컬럼으로 추가).
    # ctx['result']['companies']는 이미 rollup이 합쳐진 확장 리스트라 사용 금지.
    companies = list(agg.get('companies') or [])
    adj_entries   = ctx['adjustment_entries']
    inter_entries = ctx['intercompany_entries']
    bridge_entries = ctx['bridge_entries']
    effective_adj = adj_entries + bridge_entries

    prior_period = cf_prior_year_4q(period)
    prior_inter_entries = []
    if prior_period:
        prior_rec = consol_get_journal(group_id, prior_period) or {}
        prior_inter_entries = prior_rec.get('intercompany_entries') or []

    manuals   = _cf_get_manuals(group_id, period)
    roundings = _cf_get_roundings(group_id, period)

    target_final_ni = None
    for row in (ctx['result'] or {}).get('rows') or []:
        if str(row.get('code') or '') == '4700004':
            target_final_ni = float(row.get('final') or 0)
            break

    fund_adj = (_compute_global_sae_fund_adj(group_id, period)
                if g.get('name') == '글로벌세아' else None)
    cf_result = cf_compute(agg, effective_adj, inter_entries, companies,
                           manual_adjustments=manuals,
                           rounding_adjustments=roundings,
                           prior_inter_entries=prior_inter_entries,
                           target_final_ni=target_final_ni,
                           rollups=(ctx.get('rollups') or None),
                           fund_adjustments=fund_adj)

    # 현금정산표 4행 값
    net   = float((cf_result.get('net_cash')     or {}).get('final', 0) or 0)
    fxv   = float((cf_result.get('fx_effect')    or {}).get('final', 0) or 0)
    scp   = float((cf_result.get('scope_change') or {}).get('final', 0) or 0)
    fxp   = float((cf_result.get('fx_plug')      or {}).get('final', 0) or 0)
    beg   = float((cf_result.get('cash_begin')   or {}).get('final', 0) or 0)
    end   = float((cf_result.get('cash_end')     or {}).get('final', 0) or 0)

    # 연결정산표 현금및현금등가물(1110101) — 당기는 ctx['result']에서, 전년 4Q는 별도 계산
    consol_end_cash = None
    for row in (ctx['result'] or {}).get('rows') or []:
        if str(row.get('code') or '') == '1110101' and row.get('kind') == 'detail':
            consol_end_cash = float(row.get('final') or 0)
            break
    consol_begin_cash = (_consol_cash_final(group_id, prior_period)
                         if prior_period else None)

    # 허용 오차 — KRW 반올림 1원
    TOL = 0.5

    check1_lhs = net + fxv + fxp + scp + beg
    check1_diff = round(check1_lhs - end)
    check1_ok   = abs(check1_lhs - end) <= TOL

    check2_diff = (round(beg - consol_begin_cash)
                   if consol_begin_cash is not None else None)
    check2_ok   = (consol_begin_cash is not None
                   and abs(beg - consol_begin_cash) <= TOL)

    check3_diff = (round(end - consol_end_cash)
                   if consol_end_cash is not None else None)
    check3_ok   = (consol_end_cash is not None
                   and abs(end - consol_end_cash) <= TOL)

    return jsonify({
        'period':       period,
        'prior_period': prior_period,
        'checks': [
            {
                'name': '현금증감 등식',
                'formula': ('Ⅳ.현금증감 + Ⅴ.환율변동 + 환산차이(자동흡수) '
                            '+ 연결범위변동 + Ⅵ.기초현금 = Ⅶ.기말현금'),
                'ok': check1_ok,
                'components': {
                    'net_cash':     net,
                    'fx_effect':    fxv,
                    'fx_plug':      fxp,
                    'scope_change': scp,
                    'cash_begin':   beg,
                    'cash_end':     end,
                    'lhs_sum':      check1_lhs,
                },
                'diff': check1_diff,
            },
            {
                'name': '기초현금 = 전년 4Q 연결정산표 현금및현금등가물(1110101)',
                'ok':   check2_ok,
                'available': consol_begin_cash is not None,
                'cf_value':     beg,
                'consol_value': consol_begin_cash,
                'consol_period': prior_period or '',
                'diff': check2_diff,
                'note': '' if consol_begin_cash is not None else
                        ('전년 4Q 데이터 없음 — 검증 스킵' if prior_period else '전기 기간 산출 실패'),
            },
            {
                'name': '기말현금 = 당기 연결정산표 현금및현금등가물(1110101)',
                'ok':   check3_ok,
                'available': consol_end_cash is not None,
                'cf_value':     end,
                'consol_value': consol_end_cash,
                'consol_period': period,
                'diff': check3_diff,
                'note': '' if consol_end_cash is not None else '연결정산표에서 1110101 행을 찾지 못함',
            },
        ],
    })


@app.route('/cash-worksheet/manual/<group_id>/<period>', methods=['POST'])
@login_required
@require_permission('cash.compute')
def cash_worksheet_manual_set(group_id, period):
    # 수기입력(수기조정·단수조정·코멘트) 저장은 관리자만 허용
    if not _is_admin(session.get('username')):
        return jsonify({'error': '현금정산표 수기입력은 관리자만 가능합니다.'}), 403
    if not _valid_year(period):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    if not consol_get_group(group_id):
        return jsonify({'error': '존재하지 않는 그룹'}), 404
    if not _can_access_group(session.get('username'), group_id):
        return jsonify({'error': '해당 그룹에 접근 권한이 없습니다.'}), 403
    data = request.get_json(silent=True) or {}
    manuals = data.get('manuals') or {}
    # 기초현금 수기조정은 첫해에만 — 그 밖의 기간에 들어온 값은 거부한다
    if not _cash_begin_manual_allowed(period) and any(
            _is_cash_begin_key(k) and float(v or 0) for k, v in manuals.items()):
        return jsonify({'error': f'기초현금 수기조정은 {CASH_BEGIN_MANUAL_YEAR}년 결산기간에만 '
                                 '입력할 수 있습니다.'}), 400
    # comments/roundings 키가 명시적으로 들어왔을 때만 갱신 (없으면 기존 값 보존)
    comments  = data.get('comments')  if 'comments'  in data else None
    roundings = data.get('roundings') if 'roundings' in data else None
    rec = _cf_set_manuals(group_id, period, manuals,
                          session.get('username') or '?',
                          comments=comments, roundings=roundings)
    return jsonify({'ok': True, 'record': rec})


@app.route('/cash-worksheet/mapping')
@login_required
def cash_worksheet_mapping():
    """매핑 뷰어. ?format=json 이면 raw JSON, 아니면 HTML 테이블."""
    try:
        mapping = cf_load_mapping()
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    if request.args.get('format') == 'json':
        return jsonify(mapping)

    # v2: COA 행 단위 표 — cf_by_code 인덱스 전달
    cf_by_code = {cl['cf_code']: cl for cl in (mapping.get('cf_lines') or [])}
    total_rows = sum(len(s.get('rows') or []) for s in mapping.get('sections', []))
    return render_template('cash_worksheet_mapping.html',
                           mapping=mapping,
                           cf_by_code=cf_by_code,
                           total_rows=total_rows,
                           username=session.get('username'),
                           is_admin=_is_admin(session.get('username')))


@app.route('/cash-worksheet/mapping/save', methods=['POST'])
@login_required
@require_permission('cash.mapping')
def cash_worksheet_mapping_save():
    """COA 매핑 일괄 저장. body: {coa: [...]}.

    각 COA 객체에서 사용하는 필드: code, adj_cf_code, adj_sign,
                                     inter_cf_code, inter_sign.
    """
    data = request.get_json(silent=True) or {}
    coa = data.get('coa') or []
    if not isinstance(coa, list) or not coa:
        return jsonify({'error': 'coa 배열이 비어있습니다.'}), 400

    lock = FileLock('cf_mapping_v2_draft.json.lock', timeout=10)
    try:
        with lock:
            saved = cf_save_mapping_v2(coa,
                                       version_label=data.get('version_label'))
    except ValueError as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        return _json_error(e)
    return jsonify({
        'ok': True,
        'version': saved.get('version'),
        'updated_at': saved.get('updated_at'),
        'coa_count': len(saved.get('coa') or []),
    })


# ─────────────────────────────────────────────────────────────────────────────
# 배포용 패키지 생성
# ─────────────────────────────────────────────────────────────────────────────
DISTRIBUTE_RESULTS_DIR = RESULTS_DIR / 'distribute'
DISTRIBUTE_RESULTS_DIR.mkdir(parents=True, exist_ok=True)

# ─── 배포용 배치 자동 정리 ───────────────────────────────────────────────────
# 생성된 배포 파일은 서버에 영구 보존되므로, 보관 기간이 지난 배치 폴더를 자동 삭제한다.
DISTRIBUTE_RETENTION_DAYS = 30           # 이 일수가 지난 배치는 자동 삭제
_DISTRIBUTE_CLEANUP_INTERVAL = 3600      # 정리 작업 최소 실행 간격(초) — 요청마다 돌지 않게 스로틀
_distribute_cleanup_last = 0.0
_distribute_cleanup_lock = threading.Lock()


def _parse_manifest_dt(s):
    """manifest의 'YYYY-MM-DD HH:MM:SS' 문자열 → datetime. 실패하면 None."""
    if not s:
        return None
    try:
        return datetime.strptime(str(s).strip(), '%Y-%m-%d %H:%M:%S')
    except (ValueError, TypeError):
        return None


def _cleanup_distribute_batches(force=False):
    """보관 기간(DISTRIBUTE_RETENTION_DAYS)이 지난 배포용 배치 폴더를 삭제.

    - 기준 시각: manifest의 updated_at(없으면 created_at), 둘 다 없으면 폴더 mtime.
    - 요청마다 돌지 않도록 _DISTRIBUTE_CLEANUP_INTERVAL 간격으로 스로틀(force=True면 무시).
    - 다중 워커/동시 호출 안전: 삭제 실패는 조용히 무시(이미 지워졌으면 OK).
    반환: 삭제한 배치 수.
    """
    global _distribute_cleanup_last
    now_ts = time.time()
    if not force:
        if now_ts - _distribute_cleanup_last < _DISTRIBUTE_CLEANUP_INTERVAL:
            return 0
        with _distribute_cleanup_lock:
            if now_ts - _distribute_cleanup_last < _DISTRIBUTE_CLEANUP_INTERVAL:
                return 0
            _distribute_cleanup_last = now_ts
    else:
        _distribute_cleanup_last = now_ts

    if not DISTRIBUTE_RESULTS_DIR.exists():
        return 0

    import shutil
    max_age_sec = DISTRIBUTE_RETENTION_DAYS * 86400
    now_dt = datetime.now()
    removed = 0
    for d in DISTRIBUTE_RESULTS_DIR.iterdir():
        if not d.is_dir():
            continue
        ref_dt = None
        mani_path = d / '_manifest.json'
        if mani_path.exists():
            try:
                with open(mani_path, 'r', encoding='utf-8') as fp:
                    mani = json.load(fp) or {}
                ref_dt = (_parse_manifest_dt(mani.get('updated_at'))
                          or _parse_manifest_dt(mani.get('created_at')))
            except Exception:
                ref_dt = None
        if ref_dt is None:
            try:
                ref_dt = datetime.fromtimestamp(d.stat().st_mtime)
            except Exception:
                continue
        if (now_dt - ref_dt).total_seconds() > max_age_sec:
            try:
                shutil.rmtree(d, ignore_errors=True)
                removed += 1
            except Exception as e:
                print(f'[배포정리] 삭제 실패 {d.name}: {e}', file=sys.stderr, flush=True)
    if removed:
        print(f'[배포정리] {removed}개 배치 삭제 (>{DISTRIBUTE_RETENTION_DAYS}일 경과)',
              file=sys.stderr, flush=True)
    return removed


def _year4_list():
    """YEARS_DATA의 분기 표기('2026-1Q')에서 4자리 연도만 unique 추출."""
    out = []
    seen = set()
    for y in YEARS_DATA.get('years', []):
        m = re.match(r'^(\d{4})', str(y))
        if m and m.group(1) not in seen:
            seen.add(m.group(1))
            out.append(m.group(1))
    return sorted(out, reverse=True)


def _default_year4():
    d = str(YEARS_DATA.get('default') or '')
    m = re.match(r'^(\d{4})', d)
    return m.group(1) if m else (_year4_list()[0] if _year4_list() else '')


def _default_quarter():
    """현재 결산기간의 분기 — 배포 화면 초기 선택값."""
    m = re.match(r'^\d{4}-(\d)Q$', str(YEARS_DATA.get('default') or ''))
    return m.group(1) if m else '1'


def _is_distribute_owner(username, company_name) -> bool:
    """배포용 패키지 권한 — 자회사는 본인이 직접 담당한 회사만 (연결그룹 동료는 제외).
    관리자/무제한 사용자는 항상 True.
    """
    assigned = _assigned_companies(username)
    if assigned is None:           # 관리자 또는 미지정(=무제한)
        return True
    target = _norm_co(company_name)
    return any(_norm_co(c) == target for c in assigned)


def _accessible_companies_for(username):
    """배포용 패키지 화면에 보일 회사 목록.
    관리자: uploaded_files + 회사 마스터(업로드 대상 회사목록) 전체.
    자회사: 본인이 직접 담당한 회사만 (연결그룹 동료 제외).
    """
    seen = {}
    for f in uploaded_files:
        co = (f.get('company') or '').strip()
        if co:
            seen[_norm_company_name(co)] = co
    # 회사 마스터의 활성 회사 포함
    for n in _company_required_names(active_only=True):
        seen.setdefault(_norm_company_name(n), n)
    all_list = sorted(seen.values())

    if _is_admin(username):
        return all_list
    return [c for c in all_list if _is_distribute_owner(username, c)]


@app.route('/distribute')
@login_required
@require_permission('distribute.run')
def distribute_page():
    """배포 다운로드 (유저 모드) — 파일 생성/다운로드만."""
    uname = session.get('username')
    return render_template(
        'admin_distribute.html',
        mode='user',
        years=_year4_list(),
        default_year=_default_year4(),
        default_quarter=_default_quarter(),
        username=uname,
        is_admin=_is_admin(uname),
        companies=_accessible_companies_for(uname),
        retention_days=DISTRIBUTE_RETENTION_DAYS,
    )


@app.route('/distribute/admin')
@login_required
@require_permission('distribute.admin')
def distribute_admin_page():
    """배포 관리 (관리자 모드) — 상단 결산연도 선택 → 그 연도의 템플릿/분기(비번·오픈폐쇄)만 표시."""
    uname = session.get('username')
    years4 = _year4_list()
    sel_year = (request.args.get('year') or '').strip()
    if not re.match(r'^\d{4}$', sel_year):
        dy = _default_year4()
        sel_year = dy if dy else (years4[0] if years4 else str(datetime.now().year))

    # 선택 연도의 4개 분기: 비밀번호 설정 여부 + 배포 오픈 상태
    quarters = []
    for q in (1, 2, 3, 4):
        quarters.append({
            'q': q,
            'period': f'{sel_year}-{q}Q',
            'has_password': bool(dbuilder.get_quarter_password(sel_year, q)),
            'open': dbuilder.is_distribute_open(sel_year, q),
        })
    template_registered = dbuilder.get_template_path(sel_year) is not None

    return render_template(
        'admin_distribute.html',
        mode='admin',
        years=years4,
        default_year=_default_year4(),
        default_quarter=_default_quarter(),
        sel_year=sel_year,
        quarters=quarters,
        template_registered=template_registered,
        username=uname,
        is_admin=_is_admin(uname),
        companies=_accessible_companies_for(uname),
        retention_days=DISTRIBUTE_RETENTION_DAYS,
    )


@app.route('/distribute/templates', methods=['GET'])
@login_required
def distribute_list_templates():
    """등록된 빈 템플릿 목록 (조회는 누구나)."""
    return jsonify({'templates': dbuilder.list_templates()})


@app.route('/distribute/quarter-passwords', methods=['GET'])
@admin_required
def distribute_list_quarter_passwords():
    """등록된 분기별 시트 보호 비밀번호 목록 (배포 관리 권한 필요)."""
    return jsonify({'passwords': dbuilder.load_quarter_passwords()})


@app.route('/distribute/quarter-passwords', methods=['POST'])
@admin_required
def distribute_set_quarter_password():
    """분기별 비밀번호 설정/삭제 (배포 관리 권한 필요).
    body: {year: 'YYYY', quarter: '1'~'4', password: str (빈 문자열이면 삭제)}
    """
    data = request.get_json(force=True, silent=True) or {}
    year = str(data.get('year') or '').strip()
    quarter = str(data.get('quarter') or '').strip()
    password = str(data.get('password') or '')
    if not re.match(r'^\d{4}$', year):
        return jsonify({'error': '유효한 연도(YYYY)가 필요합니다.'}), 400
    if quarter not in ('1', '2', '3', '4'):
        return jsonify({'error': '분기(1~4)를 선택하세요.'}), 400
    if password and len(password) < 4:
        return jsonify({'error': '비밀번호는 4자 이상이어야 합니다.'}), 400
    updated = dbuilder.set_quarter_password(year, quarter, password)
    return jsonify({'ok': True, 'passwords': updated})


@app.route('/distribute/quarter-password/check', methods=['GET'])
@login_required
def distribute_check_quarter_password():
    """특정 분기에 비밀번호가 등록되어 있는지 여부만 반환 (누구나 조회 가능, 값은 미반환)."""
    year = (request.args.get('year') or '').strip()
    quarter = (request.args.get('quarter') or '').strip()
    if not re.match(r'^\d{4}$', year) or quarter not in ('1', '2', '3', '4'):
        return jsonify({'error': 'year/quarter 파라미터 오류'}), 400
    pwd = dbuilder.get_quarter_password(year, quarter)
    return jsonify({'has_password': bool(pwd)})


@app.route('/distribute/open-status', methods=['GET'])
@login_required
def distribute_open_status():
    """해당 분기 배포 오픈 여부 조회 (로그인 사용자 누구나). 값만 반환."""
    year = (request.args.get('year') or '').strip()
    quarter = (request.args.get('quarter') or '').strip()
    if not re.match(r'^\d{4}$', year) or quarter not in ('1', '2', '3', '4'):
        return jsonify({'error': 'year/quarter 파라미터 오류'}), 400
    return jsonify({'open': dbuilder.is_distribute_open(year, quarter)})


@app.route('/distribute/open', methods=['POST'])
@admin_required
def distribute_set_open():
    """분기별 배포 오픈/폐쇄 (배포 관리 권한 필요).
    body: {year: 'YYYY', quarter: '1'~'4', open: bool}
    """
    data = request.get_json(force=True, silent=True) or {}
    year = str(data.get('year') or '').strip()
    quarter = str(data.get('quarter') or '').strip()
    open_flag = bool(data.get('open'))
    if not re.match(r'^\d{4}$', year):
        return jsonify({'error': '유효한 연도(YYYY)가 필요합니다.'}), 400
    if quarter not in ('1', '2', '3', '4'):
        return jsonify({'error': '분기(1~4)를 선택하세요.'}), 400
    dbuilder.set_distribute_open(year, quarter, open_flag)
    return jsonify({'ok': True, 'open': open_flag})


def _strip_sheet_protection_bytes(data: bytes) -> bytes:
    """xlsx/xlsm(zip)의 각 워크시트 XML에서 <sheetProtection.../>(및 workbookProtection)를
    제거해 반환. openpyxl 재저장을 거치지 않으므로 서식·수식·매크로가 그대로 보존된다.
    """
    import io as _io, zipfile as _zip
    src = _io.BytesIO(data)
    out = _io.BytesIO()
    with _zip.ZipFile(src, 'r') as zin, _zip.ZipFile(out, 'w', _zip.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            content = zin.read(item.filename)
            nm = item.filename
            if nm.startswith('xl/worksheets/') and nm.endswith('.xml'):
                txt = content.decode('utf-8', 'ignore')
                txt = re.sub(r'<sheetProtection\b[^>]*?/>', '', txt)
                content = txt.encode('utf-8')
            elif nm == 'xl/workbook.xml':
                txt = content.decode('utf-8', 'ignore')
                txt = re.sub(r'<workbookProtection\b[^>]*?/>', '', txt)
                content = txt.encode('utf-8')
            zout.writestr(item, content)
    return out.getvalue()


def _sheet_xml_names(zin):
    """{워크시트 XML 경로: 시트명} — 보호 제외 시트를 가려내기 위해 필요."""
    try:
        wbx = zin.read('xl/workbook.xml').decode('utf-8', 'ignore')
        rels = zin.read('xl/_rels/workbook.xml.rels').decode('utf-8', 'ignore')
    except KeyError:
        return {}
    tgt = {m.group(1): m.group(2)
           for m in re.finditer(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels)}
    out = {}
    for m in re.finditer(r'<sheet\b[^>]*?name="([^"]*)"[^>]*?r:id="([^"]+)"', wbx):
        t = tgt.get(m.group(2), '')
        if not t:
            continue
        t = t.lstrip('/')
        nm = m.group(1).replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>')
        out['xl/' + t if not t.startswith('xl/') else t] = nm
    return out


def _apply_sheet_protection_bytes(data: bytes, password: str,
                                  skip_sheets=frozenset()) -> tuple[bytes, int]:
    """xlsx/xlsm(zip)의 각 워크시트 XML에 <sheetProtection>을 직접 써 넣는다.

    배포 생성과 동일한 설정을 쓰되 openpyxl 재저장을 거치지 않으므로
    입력값·수식·서식·매크로가 그대로 보존된다.
    """
    import io as _io, zipfile as _zip
    from openpyxl.worksheet.protection import SheetProtection
    from openpyxl.xml.functions import tostring

    prot = SheetProtection(sheet=True, password=password)
    prot.enable()
    tag = tostring(prot.to_tree())
    if isinstance(tag, bytes):
        tag = tag.decode('utf-8')
    tag = re.sub(r'\s*xmlns(:\w+)?="[^"]*"', '', tag)

    src, out = _io.BytesIO(data), _io.BytesIO()
    n = 0
    with _zip.ZipFile(src, 'r') as zin, _zip.ZipFile(out, 'w', _zip.ZIP_DEFLATED) as zout:
        names = _sheet_xml_names(zin)
        for item in zin.infolist():
            content = zin.read(item.filename)
            nm = item.filename
            if nm.startswith('xl/worksheets/') and nm.endswith('.xml'):
                txt = content.decode('utf-8', 'ignore')
                txt = re.sub(r'<sheetProtection\b[^>]*?/>', '', txt)
                if names.get(nm) not in skip_sheets:
                    # 스키마상 sheetData(및 sheetCalcPr) 바로 뒤에 와야 한다
                    m = re.search(r'(</sheetData>|<sheetData\s*/>)(\s*<sheetCalcPr\b[^>]*?/>)?', txt)
                    if m:
                        txt = txt[:m.end()] + tag + txt[m.end():]
                        n += 1
                content = txt.encode('utf-8')
            elif nm == 'xl/workbook.xml':
                txt = content.decode('utf-8', 'ignore')
                content = re.sub(r'<workbookProtection\b[^>]*?/>', '', txt).encode('utf-8')
            zout.writestr(item, content)
    return out.getvalue(), n


@app.route('/distribute/protect', methods=['POST'])
@require_permission('distribute.admin')
def distribute_protect():
    """업로드한 배포용 파일들에 해당 분기의 시트 보호 암호를 일괄 적용해 ZIP 반환.
    form: files (여러 개), year, quarter. TB(m) 시트는 자회사 입력용이라 제외한다.
    """
    import io as _io, zipfile as _zip
    files = request.files.getlist('files')
    year = (request.form.get('year') or '').strip()
    quarter = (request.form.get('quarter') or '').strip()
    if not files:
        return jsonify({'error': '파일이 없습니다.'}), 400
    if not re.match(r'^\d{4}$', year) or quarter not in ('1', '2', '3', '4'):
        return jsonify({'error': '결산 연도·분기를 선택하세요.'}), 400
    pwd = dbuilder.get_quarter_password(year, quarter)
    if not pwd:
        return jsonify({'error': f'{year}-{quarter}Q 분기 비밀번호가 등록되어 있지 않습니다. '
                                 f'위 "분기별 시트 보호 비밀번호"에서 먼저 등록하세요.'}), 400

    results, used_names = [], {}
    out_zip = _io.BytesIO()
    with _zip.ZipFile(out_zip, 'w', _zip.ZIP_DEFLATED) as zf:
        for f in files:
            name = (f.filename or 'file.xlsm')
            if not name.lower().endswith(('.xlsm', '.xlsx')):
                results.append(f'[스킵] {name} — xlsx/xlsm 아님')
                continue
            try:
                locked, cnt = _apply_sheet_protection_bytes(
                    f.read(), pwd, dbuilder.UNPROTECTED_SHEETS)
                arc = name
                if arc in used_names:
                    used_names[arc] += 1
                    stem, dot, ext = arc.rpartition('.')
                    arc = f'{stem}({used_names[name]}){dot}{ext}' if dot else f'{arc}({used_names[name]})'
                else:
                    used_names[arc] = 0
                zf.writestr(arc, locked)
                results.append(f'[완료] {name} — 시트 {cnt}개 보호')
            except _zip.BadZipFile:
                results.append(f'[실패] {name} — 파일 열기암호가 걸렸거나 유효한 엑셀이 아님')
            except Exception as e:
                results.append(f'[실패] {name} — {type(e).__name__}: {e}')
        zf.writestr('_보호설정_결과.txt',
                    f'{year}-{quarter}Q 분기 비밀번호로 시트 보호 적용 '
                    f'(제외: {", ".join(sorted(dbuilder.UNPROTECTED_SHEETS))})\n\n'
                    + '\n'.join(results))

    if not any(r.startswith('[완료]') for r in results):
        return jsonify({'error': '보호 설정된 파일이 없습니다.', 'results': results}), 400
    out_zip.seek(0)
    return send_file(out_zip, as_attachment=True,
                     download_name=f'배포파일_보호설정_{year}-{quarter}Q.zip',
                     mimetype='application/zip')


@app.route('/distribute/unprotect', methods=['POST'])
@require_permission('distribute.admin')
def distribute_unprotect():
    """업로드한 배포용 파일들의 시트 보호를 일괄 해제해 ZIP으로 반환 (관리자 전용).
    form: files (여러 개, .xlsm/.xlsx). 파일 열기암호가 걸린 파일은 해제 불가(개별 스킵).
    """
    import io as _io, zipfile as _zip
    files = request.files.getlist('files')
    if not files:
        return jsonify({'error': '파일이 없습니다.'}), 400

    results = []
    used_names = {}
    out_zip = _io.BytesIO()
    with _zip.ZipFile(out_zip, 'w', _zip.ZIP_DEFLATED) as zf:
        for f in files:
            name = (f.filename or 'file.xlsm')
            if not name.lower().endswith(('.xlsm', '.xlsx')):
                results.append(f'[스킵] {name} — xlsx/xlsm 아님')
                continue
            try:
                unlocked = _strip_sheet_protection_bytes(f.read())
                # 파일명 중복 방지
                arc = name
                if arc in used_names:
                    used_names[arc] += 1
                    stem, dot, ext = arc.rpartition('.')
                    arc = f'{stem}({used_names[name]}){dot}{ext}' if dot else f'{arc}({used_names[name]})'
                else:
                    used_names[arc] = 0
                zf.writestr(arc, unlocked)
                results.append(f'[완료] {name}')
            except _zip.BadZipFile:
                results.append(f'[실패] {name} — 파일 열기암호가 걸렸거나 유효한 엑셀이 아님')
            except Exception as e:
                results.append(f'[실패] {name} — {type(e).__name__}: {e}')
        # 처리 결과 요약 텍스트 동봉
        zf.writestr('_보호해제_결과.txt', '\n'.join(results))

    if not any(r.startswith('[완료]') for r in results):
        return jsonify({'error': '보호 해제된 파일이 없습니다.', 'results': results}), 400

    out_zip.seek(0)
    return send_file(out_zip, as_attachment=True,
                     download_name='배포파일_보호해제.zip',
                     mimetype='application/zip')


@app.route('/distribute/template/<year>/download')
@admin_required
def distribute_download_template(year):
    """등록된 빈 패키지 템플릿 내려받기 — 고쳐서 다시 등록할 수 있도록."""
    if not re.match(r'^\d{4}$', year or ''):
        return jsonify({'error': '결산연도가 올바르지 않습니다.'}), 400
    path = dbuilder.get_template_path(year)
    if not path:
        return jsonify({'error': f'{year}년 템플릿이 등록되어 있지 않습니다.'}), 404
    return send_file(Path(path).resolve(), as_attachment=True,
                     download_name=f'빈패키지템플릿_{year}.xlsm',
                     mimetype='application/vnd.ms-excel.sheet.macroEnabled.12')


@app.route('/distribute/template', methods=['POST'])
@admin_required
def distribute_upload_template():
    """빈 패키지 템플릿 업로드 — 배포 관리 권한 필요. form: year, file"""
    year = (request.form.get('year') or '').strip()
    if not re.match(r'^\d{4}$', year):
        return jsonify({'error': '유효한 연도(YYYY)를 선택하세요.'}), 400
    if 'file' not in request.files:
        return jsonify({'error': '파일이 없습니다.'}), 400
    f = request.files['file']
    if not f.filename or not f.filename.lower().endswith('.xlsm'):
        return jsonify({'error': '.xlsm 파일만 등록 가능합니다.'}), 400
    try:
        out = dbuilder.save_template(f, year)
        return jsonify({'ok': True, 'path': str(out)})
    except Exception as e:
        return _json_error(e)


@app.route('/distribute/generate', methods=['POST'])
@login_required
@require_permission('distribute.run')
def distribute_generate():
    """
    body(JSON): {
      year: '2026', quarter: '1',
      companies: ['글로벌세아', ...],
    }
    시트 보호 암호: 관리자가 사전에 분기별로 등록한 비밀번호를 자동 사용.
                  등록 안 되어 있으면 400 에러.
    권한:
      · 관리자: 모든 회사 가능
      · 자회사: 본인 담당 회사 또는 같은 연결그룹의 동료 회사만
    반환: { batch_id, results: [...] }  — results에는 file_password 노출 안 함
    """
    _cleanup_distribute_batches()        # 보관기간 지난 배치 정리 (스로틀됨)
    uname = session.get('username')
    is_admin = _is_admin(uname)
    data = request.get_json(force=True, silent=True) or {}
    year = str(data.get('year') or '').strip()
    quarter = str(data.get('quarter') or '').strip()
    companies = data.get('companies') or []

    if not re.match(r'^\d{4}$', year):
        return jsonify({'error': '유효한 연도가 필요합니다.'}), 400
    if quarter not in ('1', '2', '3', '4'):
        return jsonify({'error': '분기(1~4)를 선택하세요.'}), 400
    if not isinstance(companies, list) or not companies:
        return jsonify({'error': '회사를 1개 이상 선택하세요.'}), 400

    # 배포 오픈 여부 — 폐쇄 상태면 자회사(비관리자)는 생성 불가 (환율 확정 전 방지)
    if not is_admin and not dbuilder.is_distribute_open(year, quarter):
        return jsonify({
            'error': f'{year}-{quarter}Q 배포가 아직 열리지 않았습니다. '
                     f'환율 확정 후 관리자가 배포를 열면 파일을 생성할 수 있습니다.'
        }), 403

    # 분기별 비밀번호 조회 — 미등록이면 생성 불가
    quarter_pwd = dbuilder.get_quarter_password(year, quarter)
    if not quarter_pwd:
        return jsonify({
            'error': f'{year}-{quarter}Q 시트 보호 비밀번호가 등록되지 않았습니다. '
                     f'관리자에게 분기 비밀번호 등록을 요청하세요.'
        }), 400

    # 권한 체크 — 자회사 사용자는 본인이 직접 담당한 회사만 (연결그룹 동료 제외)
    if not is_admin:
        denied = [c for c in companies if not _is_distribute_owner(uname, c)]
        if denied:
            return jsonify({
                'error': f'담당하지 않는 회사가 포함되어 있습니다: {", ".join(denied[:5])}'
            }), 403

    tpl = dbuilder.get_template_path(year)
    if not tpl:
        return jsonify({'error': f'{year}년 템플릿이 등록되지 않았습니다. 관리자에게 문의하세요.'}), 400

    # 배치 폴더 (소유자명 포함하여 격리)
    # 클라이언트가 batch_id를 보내면 재사용(같은 배치에 누적), 없으면 새로 생성
    safe_owner = re.sub(r'[^A-Za-z0-9_-]', '_', uname or 'anon')
    batch_id = (data.get('batch_id') or '').strip()
    if batch_id:
        # 보안: 외부에서 임의 경로 못 쓰도록 형식 검증
        if not re.match(r'^[0-9A-Za-z_\-]+$', batch_id):
            return jsonify({'error': '잘못된 batch_id'}), 400
    else:
        batch_id = f"{year}-{quarter}Q_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{safe_owner}"
    batch_dir = DISTRIBUTE_RESULTS_DIR / batch_id
    batch_dir.mkdir(parents=True, exist_ok=True)

    # 기존 배치 사용 시 소유자 일치 확인 (관리자 제외)
    mani_path = batch_dir / '_manifest.json'
    if mani_path.exists() and not _is_admin(uname):
        try:
            with open(mani_path, 'r', encoding='utf-8') as fp:
                _prev = json.load(fp)
            if _prev.get('created_by') and _prev.get('created_by') != uname:
                return jsonify({'error': '해당 배치에 추가할 권한이 없습니다.'}), 403
        except Exception:
            pass

    target_year = int(year)
    target_quarter = int(quarter)

    results = []
    for co in companies:
        co = (co or '').strip()
        if not co:
            continue
        try:
            r = dbuilder.build_distribution_package(
                template_path=tpl,
                output_dir=batch_dir,
                company=co,
                target_year=target_year,
                target_quarter=target_quarter,
                uploaded_files=uploaded_files,
                file_password=None,                       # 파일 열기 암호 없음
                sheet_protect_password=quarter_pwd,        # 분기별 공통 비밀번호로 시트 보호
            )
        except Exception as e:
            r = {
                'ok': False, 'company': co, 'error': str(e),
                'output_path': '', 'file_password': '',
                'source_bs': '', 'source_pl': '', 'pl_scale': 1.0,
                'wrote_bs': 0, 'wrote_pl': 0,
                'missing_bs': [], 'missing_pl': [],
            }
        results.append(r)

    # 매니페스트 누적 (기존 + 신규) — file_password는 저장하지 않음 (분기 비번 사용)
    prev_mani = {}
    if mani_path.exists():
        try:
            with open(mani_path, 'r', encoding='utf-8') as fp:
                prev_mani = json.load(fp) or {}
        except Exception:
            prev_mani = {}
    prev_results = prev_mani.get('results') or []
    # 새 결과에서 file_password 제거 (manifest에도 분기 비번을 따로 저장하지 않음)
    clean_results = []
    for r in results:
        rr = dict(r)
        rr.pop('file_password', None)
        clean_results.append(rr)
    all_results = prev_results + clean_results
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    manifest = {
        'batch_id': batch_id,
        'year': year, 'quarter': quarter,
        'created_at': prev_mani.get('created_at') or now_str,
        'updated_at': now_str,
        'created_by': session.get('username'),
        'pwd_mode': 'quarter',
        'results': all_results,
    }
    try:
        with open(mani_path, 'w', encoding='utf-8') as fp:
            json.dump(manifest, fp, ensure_ascii=False, indent=2)
    except Exception:
        pass

    # CSV — 분기 비밀번호 방식이므로 비밀번호 컬럼 제거
    try:
        csv_path = batch_dir / '_생성목록.csv'
        with open(csv_path, 'w', encoding='utf-8-sig', newline='') as fp:
            import csv as _csv
            w = _csv.writer(fp)
            w.writerow(['회사명', '파일명', 'BS 출처', 'PL 출처', 'PL 배수',
                        'BS 채움', 'PL 채움', '미매칭 BS 코드 수', '미매칭 PL 코드 수', '오류'])
            for r in all_results:
                if not r.get('ok'):
                    w.writerow([r.get('company'), '', '', '', '', 0, 0, 0, 0, r.get('error') or ''])
                else:
                    w.writerow([
                        r['company'],
                        Path(r['output_path']).name,
                        r['source_bs'], r['source_pl'],
                        f"{r['pl_scale']:.4f}",
                        r['wrote_bs'], r['wrote_pl'],
                        len(r['missing_bs']), len(r['missing_pl']),
                        '',
                    ])
    except Exception:
        pass

    # 응답: file_password 제거 (모든 사용자) — 분기 비번은 관리자만 별도 페이지에서 조회
    response_results = []
    for r in results:
        rr = dict(r)
        rr.pop('file_password', None)
        response_results.append(rr)
    return jsonify({'ok': True, 'batch_id': batch_id, 'results': response_results})


@app.route('/distribute/download', methods=['GET'])
@login_required
@require_permission('distribute.run')
def distribute_download():
    """
    개별 파일 / CSV / ZIP 다운로드.
    Query: batch=<batch_id>, [file=<filename>] 또는 [kind=csv|zip]

    권한:
      · 관리자: 모든 배치·모든 파일 접근 가능
      · 자회사: 어떤 배치든 본인 담당 회사의 .xlsm만 가능 (CSV/ZIP/manifest 차단)
    """
    uname = session.get('username')
    is_admin = _is_admin(uname)

    batch = (request.args.get('batch') or '').strip()
    if not batch or '..' in batch or '/' in batch or '\\' in batch:
        return jsonify({'error': '잘못된 batch_id'}), 400
    batch_dir = DISTRIBUTE_RESULTS_DIR / batch
    if not batch_dir.exists() or not batch_dir.is_dir():
        return jsonify({'error': '배치를 찾을 수 없음'}), 404

    # 배포 폐쇄 분기의 파일은 자회사(비관리자)에게 다운로드 차단
    # (batch_id 접두사 'YYYY-NQ_' 로 분기 판별)
    if not is_admin:
        _pm = re.match(r'^(\d{4})-([1-4])Q', batch)
        if _pm and not dbuilder.is_distribute_open(_pm.group(1), _pm.group(2)):
            return jsonify({'error': '해당 분기 배포가 닫혀 있어 다운로드할 수 없습니다. 관리자에게 문의하세요.'}), 403

    kind = (request.args.get('kind') or '').strip().lower()
    file_name = (request.args.get('file') or '').strip()

    # CSV(비밀번호목록)는 항상 관리자만
    if kind == 'csv' and not is_admin:
        return jsonify({'error': '비밀번호가 포함된 파일은 관리자만 다운로드할 수 있습니다.'}), 403

    if kind == 'csv':
        p = batch_dir / '_비밀번호목록.csv'
        if not p.exists():
            return jsonify({'error': 'CSV 파일이 없습니다'}), 404
        return send_file(str(p), as_attachment=True,
                         download_name=f'{batch}_passwords.csv',
                         mimetype='text/csv')

    if kind == 'zip':
        # 일괄(ZIP) 다운로드.
        #   · 관리자 : 모든 .xlsm + _비밀번호목록.csv
        #   · 자회사 : 본인 담당 회사의 .xlsm 만 (비밀번호 CSV 제외)
        import zipfile, tempfile
        include_csv = False
        members = []   # (원본경로, zip 내부 이름)
        if is_admin:
            members = [(p, p.name) for p in sorted(batch_dir.glob('*.xlsm'))]
            include_csv = True
        else:
            try:
                with open(batch_dir / '_manifest.json', 'r', encoding='utf-8') as fp:
                    mani = json.load(fp)
            except Exception:
                return jsonify({'error': '배치 메타데이터를 확인할 수 없습니다.'}), 403
            for r in (mani.get('results') or []):
                if not r.get('ok'):
                    continue
                outp = r.get('output_path') or ''
                co = r.get('company')
                if not outp:
                    continue
                fpath = batch_dir / Path(outp).name
                if (fpath.exists() and fpath.suffix.lower() == '.xlsm'
                        and _is_distribute_owner(uname, co)):
                    members.append((fpath, fpath.name))
            if not members:
                return jsonify({'error': '다운로드할 수 있는 본인 담당 파일이 없습니다.'}), 404

        tmp = tempfile.NamedTemporaryFile(delete=False, suffix='.zip')
        tmp.close()
        try:
            with zipfile.ZipFile(tmp.name, 'w', zipfile.ZIP_DEFLATED) as zf:
                for src, arc in members:
                    zf.write(str(src), arc)
                if include_csv:
                    csv_p = batch_dir / '_비밀번호목록.csv'
                    if csv_p.exists():
                        zf.write(str(csv_p), '_비밀번호목록.csv')
            return send_file(tmp.name, as_attachment=True,
                             download_name=f'{batch}.zip',
                             mimetype='application/zip')
        except Exception as e:
            return jsonify({'error': str(e)}), 500

    if file_name:
        # 경로 traversal 방지
        if '..' in file_name or '/' in file_name or '\\' in file_name:
            return jsonify({'error': '잘못된 파일명'}), 400

        # 자회사 사용자는 .xlsm 패키지 파일만 + 본인 담당 회사 파일만 허용
        if not is_admin:
            if not file_name.lower().endswith('.xlsm'):
                return jsonify({'error': '해당 파일은 관리자만 다운로드할 수 있습니다.'}), 403
            # manifest에서 파일명 → 회사명 매칭 후 권한 검사
            try:
                with open(batch_dir / '_manifest.json', 'r', encoding='utf-8') as fp:
                    mani = json.load(fp)
            except Exception:
                return jsonify({'error': '배치 메타데이터를 확인할 수 없습니다.'}), 403
            matched_co = None
            for r in (mani.get('results') or []):
                if not r.get('ok'):
                    continue
                outp = r.get('output_path') or ''
                if outp and Path(outp).name == file_name:
                    matched_co = r.get('company')
                    break
            if not matched_co:
                return jsonify({'error': '회사 정보를 확인할 수 없는 파일입니다.'}), 403
            if not _is_distribute_owner(uname, matched_co):
                return jsonify({'error': f'담당하지 않는 회사의 파일입니다: {matched_co}'}), 403

        p = batch_dir / file_name
        if not p.exists() or not p.is_file():
            return jsonify({'error': '파일을 찾을 수 없음'}), 404
        return send_file(str(p), as_attachment=True, download_name=p.name)

    return jsonify({'error': 'kind 또는 file 파라미터가 필요합니다'}), 400


@app.route('/distribute/recent', methods=['GET'])
@login_required
@require_permission('distribute.run')
def distribute_recent():
    """최근 생성한 배포용 배치 목록 — 페이지 재진입 시 결과표 복원용.

    생성된 파일과 _manifest.json 은 서버에 그대로 보존되므로, 다운로드 전에
    다른 페이지로 이동했다 돌아와도 이 API로 직전 결과를 다시 불러올 수 있다.

    권한:
      · 관리자: 모든 배치
      · 자회사: 본인이 생성한(created_by) 배치만
    각 배치의 manifest.results 를 그대로 포함 (file_password 는 애초에 미저장).
    """
    _cleanup_distribute_batches()        # 보관기간 지난 배치 정리 (스로틀됨)
    uname = session.get('username')
    is_admin = _is_admin(uname)
    try:
        limit = int(request.args.get('limit') or 20)
    except (TypeError, ValueError):
        limit = 20
    limit = max(1, min(limit, 100))

    batches = []
    if DISTRIBUTE_RESULTS_DIR.exists():
        for d in DISTRIBUTE_RESULTS_DIR.iterdir():
            if not d.is_dir():
                continue
            mani_path = d / '_manifest.json'
            if not mani_path.exists():
                continue
            try:
                with open(mani_path, 'r', encoding='utf-8') as fp:
                    mani = json.load(fp) or {}
            except Exception:
                continue
            if not is_admin and mani.get('created_by') != uname:
                continue
            results = mani.get('results') or []
            ok_n = sum(1 for r in results if r.get('ok'))
            batches.append({
                'batch_id':   mani.get('batch_id') or d.name,
                'year':       mani.get('year'),
                'quarter':    mani.get('quarter'),
                'created_at': mani.get('created_at'),
                'updated_at': mani.get('updated_at') or mani.get('created_at'),
                'created_by': mani.get('created_by'),
                'is_mine':    mani.get('created_by') == uname,
                'ok_count':   ok_n,
                'fail_count': len(results) - ok_n,
                'results':    results,
            })
    # 최신순 ('YYYY-MM-DD HH:MM:SS' 문자열은 사전식 정렬이 곧 시간순)
    batches.sort(key=lambda b: (b.get('updated_at') or ''), reverse=True)
    return jsonify({'batches': batches[:limit]})


# ─────────────────────────────────────────────────────────────────────────────
# COA Audit — 회사 패키지에서 발견되는 코드 중 등록 안 된 것 검출 (관리자 전용)
# ─────────────────────────────────────────────────────────────────────────────
_COA_AUDIT_PREFIX_RULES = [
    # (prefix tuple, section, section_full, section_sign, type)
    (('42', '43', '45', '48', '52', '53'), 'Ⅰ-2',
     'Ⅰ.  영업활동으로 인한 현금흐름 > 2. 현금의 유출이 없는 비용등의 가산', '+', ''),
    (('41', '44', '46'),                   'Ⅰ-3',
     'Ⅰ.  영업활동으로 인한 현금흐름 > 3. 현금의 유입이 없는 수익등의 차감', '-', ''),
]


def _coa_audit_section_for(code: str):
    """code의 prefix로 (section, section_full, section_sign, type) 추천. 매칭 없으면 None."""
    p2 = code[:2]
    for prefixes, sec, sec_full, sign, ty in _COA_AUDIT_PREFIX_RULES:
        if p2 in prefixes:
            return sec, sec_full, sign, ty
    return None


def _is_header_or_subtotal_code(code: str) -> bool:
    """헤더/subtotal 추정: 7자리 자연 코드 중 끝 5자리 이상이 모두 0.
    예: 1100000(유동자산), 4100000(매출액), 5300000(제조경비) → True
        5300103(개별계정) → False
    """
    if not code or not code[0].isdigit():
        return False
    return len(code) >= 6 and code[-5:] == '00000'


def _cf_lines_eligible_natural(code: str) -> bool:
    """자연 코드가 cf_lines 후보가 될 수 있는지.
    - PL prefix 41/42/43/44/45/46/48/52/53 (사용자 도메인 규칙: 비용/수익/MF)
    - 헤더/subtotal 제외
    BS prefix(1/2/3)는 cf_lines에 들어가지 않으므로 False.
    """
    if not code or not code[0].isdigit():
        return False
    if _is_header_or_subtotal_code(code):
        return False
    p2 = code[:2]
    return p2 in ('41', '42', '43', '44', '45', '46', '48', '52', '53')


def _coa_audit_recommend(code: str) -> dict:
    """코드에 대한 cf_lines 등록 권장도.
    {'level': 'line'|'review'|'ni', 'reason': '...'}

    line  : 자체 CF 라인으로 등록 권장 (영업외수익/비용, 중단사업)
    review: 사례별 판단 필요 (MF 제조경비, CF*)
    ni    : NI에 흡수되는 게 일반적 → cf_lines에 별도 행 불필요 (매출/원가/판관비/법인세)
    """
    if code.upper().startswith('CF'):
        return {'level': 'review', 'reason': 'WC 라인 — 영업자산부채 변동'}
    p2 = code[:2]
    if p2 in ('44', '45', '46'):
        return {'level': 'line',
                'reason': '영업외수익/비용/중단사업 — 자체 CF 라인이 일반적'}
    if p2 in ('52', '53'):
        return {'level': 'review',
                'reason': 'MF 제조경비 — 비현금 비용(상각비 등)만 자체 라인, 나머지는 NI 흡수'}
    if p2 in ('41', '42', '43', '48'):
        return {'level': 'ni',
                'reason': '매출/원가/판관비/법인세 — NI 흡수 (자체 라인 불필요)'}
    return {'level': 'review', 'reason': ''}


def _coa_audit_scan(year_filter=None):
    """업로드된 패키지를 스캔해 BS/PL_MF/CF 시트의 ref_code 수집.
    consol_template + cf_mapping_v2.coa + cf_mapping_v2.cf_lines 와 비교해 누락 보고.

    cf_lines 누락 후보 — 다음 중 하나:
      (a) CF* 접두 코드 (CF1/CF2/...)
      (b) PL/MF 자연 코드 (prefix 41~46/48/52/53), 단 헤더/subtotal 제외

    coa 누락 후보 — 자연 코드 중 cf_lines 후보 조건과 동일 (consol_template detail 미등록).

    반환:
      {
        'period_summary': {year: {scanned_files: N, companies: [...]}},
        'missing_in_cf_lines': [{code, label, prefix_section, ...}],
        'missing_in_coa':      [{code, label, prefix_section, ...}],
        'registered_summary':  {...},
      }

    year_filter : None이면 전체. 특정 year (예: '2026-1Q')이면 그 분기만.
    """
    # 1) 등록된 코드 집합
    try:
        with open('consol_template.json', encoding='utf-8') as f:
            tpl = json.load(f)
        tpl_detail = {str(r['code']) for r in tpl.get('rows', [])
                      if r.get('kind') == 'detail' and r.get('code')}
    except Exception:
        tpl_detail = set()

    try:
        cf_mapping = cf_load_mapping()
    except Exception:
        cf_mapping = {'coa': [], 'cf_lines': []}
    coa_codes = {c['code'] for c in (cf_mapping.get('coa') or [])}
    cf_line_codes = {cl['cf_code'] for cl in (cf_mapping.get('cf_lines') or [])
                     if cl.get('cf_code') not in ('_NI_', '_NONE_')}

    # 2) 업로드 파일 스캔
    seen = {}            # code -> {'label': str, 'seen_in': [(co, year, sheet)], 'any_nonzero': bool}
    period_summary = {}  # year -> {scanned_files, companies set}

    for f in uploaded_files:
        year = f.get('year') or ''
        if year_filter and year != year_filter:
            continue
        period_summary.setdefault(year, {'scanned_files': 0, 'companies': set()})
        period_summary[year]['scanned_files'] += 1
        co = f.get('company') or ''
        if co:
            period_summary[year]['companies'].add(co)

        sheets = ((f.get('extracted') or {}).get('sheets') or {})
        for sheet_name in ('BS', 'PL_MF', 'CF'):
            data = sheets.get(sheet_name) or {}
            for key, v in data.items():
                if not (isinstance(key, str) and key and not key.startswith('LBL::')):
                    continue
                # CF sheet의 'CF1xxx::라벨' 형식 같은 변형 제거 — '::' 앞이 코드
                code = key.split('::', 1)[0] if '::' in key else key
                # 영문/숫자/CF접두만 유효 코드로 인정
                if not (code and (code[0].isdigit() or code.upper().startswith('CF'))):
                    continue
                meta = seen.setdefault(code, {
                    'label': '', 'seen_in': [], 'any_nonzero': False
                })
                if not meta['label']:
                    meta['label'] = (v.get('kor') or '').strip()
                val = v.get('value') or 0
                if val:
                    meta['any_nonzero'] = True
                meta['seen_in'].append((co, year, sheet_name))

    # 3) 누락 분류 — 자연 코드(숫자 시작)와 CF* 분리
    missing_in_cf_lines = []
    missing_in_coa = []
    for code, meta in seen.items():
        is_cf_star = code.upper().startswith('CF')
        eligible_natural = (not is_cf_star) and _cf_lines_eligible_natural(code)
        # cf_lines 후보가 아니면 (BS 자연 코드 / 헤더 / 미해당 prefix) 스킵
        if not (is_cf_star or eligible_natural):
            continue

        in_coa = code in coa_codes
        in_cf_lines = code in cf_line_codes

        # cf_lines 누락 검출 — 합산 시 자동 조회되려면 등록 필요
        if not in_cf_lines:
            rec = _coa_audit_section_for(code) if not is_cf_star else None
            recommend = _coa_audit_recommend(code)
            missing_in_cf_lines.append({
                'code': code,
                'label': meta['label'],
                'prefix_section': rec[0] if rec else (
                    'Ⅰ-4' if is_cf_star else '미지정'
                ),
                'section_full': rec[1] if rec else (
                    'Ⅰ.  영업활동으로 인한 현금흐름 > 4. 영업활동으로 인한 자산부채의 변동'
                    if is_cf_star else ''
                ),
                'section_sign': rec[2] if rec else ('WC' if is_cf_star else ''),
                'type': rec[3] if rec else (
                    'asset' if code.startswith('CF1') else
                    'liability' if code.startswith('CF2') else ''
                ),
                'recommend':       recommend['level'],
                'recommend_reason': recommend['reason'],
                'seen_in':   [{'co': c, 'year': y, 'sheet': s} for c, y, s in meta['seen_in'][:20]],
                'seen_count': len(meta['seen_in']),
                'any_nonzero': meta['any_nonzero'],
                'is_cf_star':  is_cf_star,
            })

        # coa 누락 검출 — 매핑 편집을 위해서는 coa에도 필요 (PL/MF 자연 코드 한정)
        if eligible_natural and (not in_coa):
            missing_in_coa.append({
                'code': code,
                'label': meta['label'],
                'prefix_section': _coa_audit_section_for(code)[0]
                    if _coa_audit_section_for(code) else '미지정',
                'seen_count': len(meta['seen_in']),
                'any_nonzero': meta['any_nonzero'],
            })

    # period_summary의 set → list 직렬화
    out_period = {y: {'scanned_files': v['scanned_files'],
                      'companies': sorted(v['companies'])}
                  for y, v in period_summary.items()}

    return {
        'period_summary': out_period,
        'missing_in_cf_lines': sorted(missing_in_cf_lines,
                                      key=lambda x: (not x['any_nonzero'], x['code'])),
        'missing_in_coa':      sorted(missing_in_coa,
                                      key=lambda x: (not x['any_nonzero'], x['code'])),
        'registered_summary': {
            'consol_template_detail': len(tpl_detail),
            'cf_mapping_coa':         len(coa_codes),
            'cf_mapping_cf_lines':    len(cf_line_codes),
        },
        'year_filter': year_filter or '전체',
    }


@app.route('/admin/coa-audit')
@require_permission('coa.audit')
def admin_coa_audit_page():
    """COA Audit 페이지 (관리자 전용)."""
    # 직접 추가 폼의 섹션 선택지 — 현재 매핑에서 실제 사용 중인 문자열을 그대로 사용해야
    # (section_full 의 공백까지 동일) 새 라인이 기존 섹션에 정확히 합류한다.
    cf_sections = []
    try:
        _m = cf_load_mapping()
        _seen = {}
        for _l in (_m.get('cf_lines') or []):
            _sec = str(_l.get('section') or '').strip()
            if _sec and _sec not in _seen:
                _seen[_sec] = {
                    'section': _sec,
                    'section_full': _l.get('section_full') or '',
                    'section_sign': _l.get('section_sign') or '+',
                }
        cf_sections = [_seen[k] for k in sorted(_seen)]
    except Exception:
        cf_sections = []
    return render_template(
        'admin_coa_audit.html',
        years=YEARS_DATA['years'],
        default_year=YEARS_DATA.get('default') or '',
        cf_sections=cf_sections,
        username=session.get('username'),
        is_admin=True,
    )


@app.route('/admin/coa-audit/scan', methods=['GET'])
@require_permission('coa.audit')
def admin_coa_audit_scan_api():
    year = request.args.get('year') or ''
    if year and not _valid_year(year):
        return jsonify({'error': '유효하지 않은 결산기간'}), 400
    report = _coa_audit_scan(year_filter=year or None)
    return jsonify(report)


@app.route('/admin/coa-audit/add-cf-lines', methods=['POST'])
@require_permission('coa.audit')
def admin_coa_audit_add_cf_lines():
    """선택한 누락 코드들을 cf_mapping_v2_draft.json의 cf_lines에 일괄 추가.

    body: {
      items: [
        {cf_code, name, section, section_full, section_sign, type}, ...
      ]
    }
    """
    data = request.get_json(silent=True) or {}
    items = data.get('items') or []
    if not isinstance(items, list) or not items:
        return jsonify({'error': 'items 배열이 비어있습니다.'}), 400

    lock = FileLock('cf_mapping_v2_draft.json.lock', timeout=10)
    try:
        with lock:
            mapping = cf_load_mapping()
            existing = {cl['cf_code'] for cl in (mapping.get('cf_lines') or [])}
            added = []
            skipped = []
            for it in items:
                code = str(it.get('cf_code') or '').strip()
                if not code:
                    skipped.append({'cf_code': code, 'reason': '코드 누락'})
                    continue
                if code in existing:
                    skipped.append({'cf_code': code, 'reason': '이미 존재'})
                    continue
                section = str(it.get('section') or '').strip()
                # prefix-section 일관성 검증 (자연 코드 한정)
                if code and code[0].isdigit():
                    p2 = code[:2]
                    if p2 in ('42','43','45','48','52','53') and section != 'Ⅰ-2':
                        skipped.append({'cf_code': code,
                                        'reason': f'비용계정 prefix {p2}xxxxx은 Ⅰ-2만 허용 (요청 {section})'})
                        continue
                    if p2 in ('41','44','46') and section != 'Ⅰ-3':
                        skipped.append({'cf_code': code,
                                        'reason': f'수익계정 prefix {p2}xxxxx은 Ⅰ-3만 허용 (요청 {section})'})
                        continue
                new_row = {
                    'cf_code': code,
                    'name':         str(it.get('name') or '').strip(),
                    'section':      section,
                    'section_full': str(it.get('section_full') or '').strip(),
                    'section_sign': str(it.get('section_sign') or '+').strip(),
                    'type':         str(it.get('type') or '').strip(),
                }
                mapping.setdefault('cf_lines', []).append(new_row)
                existing.add(code)
                added.append(code)

            # 백업 후 저장
            from pathlib import Path as _P
            mp = _P('cf_mapping_v2_draft.json')
            if mp.exists():
                import shutil
                shutil.copyfile(str(mp), str(mp.with_suffix('.json.bak')))
            with open('cf_mapping_v2_draft.json', 'w', encoding='utf-8') as fp:
                json.dump(mapping, fp, ensure_ascii=False, indent=2)
            mapping['updated_at'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    except Exception as e:
        return _json_error(e)

    return jsonify({'ok': True, 'added': added, 'skipped': skipped,
                    'cf_lines_total': len(mapping.get('cf_lines') or [])})


_load_state()

if __name__ == '__main__':
    print("=" * 50)
    print("연결 재무보고 통합 시스템")
    print("브라우저에서 http://localhost:5000 접속")
    print("종료: 이 창에서 Ctrl+C")
    print("=" * 50)
    app.run(debug=False, host='0.0.0.0', port=5000, use_reloader=False, threaded=True,
            extra_files=None)
    # ↑ 템플릿 자동 반영 필요 시: debug=True, use_reloader=True 로 변경 (개발용)
