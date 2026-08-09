# -*- coding: utf-8 -*-
"""
시공사분석 보고서 자동 생성기
- 재무데이터 엑셀 파일을 읽어서 시공사분석 보고서 엑셀 생성
- 요약 재무상태표, 요약 손익계산서, 재무비율 자동 채우기
_organized by CIB
"""
import sys
import os
import re
import copy
import json

if sys.platform == 'win32':
    sys.stdin.reconfigure(encoding='utf-8', errors='replace')
    sys.stdout.reconfigure(encoding='utf-8')

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl 설치 중...")
    os.system(f"{sys.executable} -m pip install openpyxl")
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(SCRIPT_DIR, "재무데이터")
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "시공사분석")
SHIGONG_FILE = os.path.join(SCRIPT_DIR, "templates", "25년도 종합건설사업자 시공능력평가결과(누리집).xlsx")
SHIGONG_CORP_CACHE = os.path.join(SCRIPT_DIR, ".cache", "shigong_corp_map.json")
FINANCIAL_CONVERTER = os.path.join(SCRIPT_DIR, "재무데이터_엑셀변환.py")

# 재무데이터 엑셀의 열 매핑 — 공시 시차 반영, 최신 16개 분기 자동 생성
def _build_template_columns():
    """공시 시차를 반영하여 최신 공시 가능 분기부터 역순 16개 분기 생성.
    분기보고서 마감 약 45일 기준 + FORCE_LATEST_PERIOD 환경변수 override."""
    import os
    from datetime import date, timedelta

    override = os.environ.get("FORCE_LATEST_PERIOD")
    if override:
        try:
            yr_s, qt_s = override.split("_")
            qi_map = {"1Q": 0, "2Q": 1, "3Q": 2, "4Q": 3}
            latest_year, latest_qi = int(yr_s), qi_map[qt_s]
        except (ValueError, KeyError):
            override = None

    if not override:
        today = date.today()
        ref = today - timedelta(days=46)
        m, y = ref.month, ref.year
        if m <= 3:
            latest_year, latest_qi = y - 1, 3
        elif m <= 6:
            latest_year, latest_qi = y, 0
        elif m <= 9:
            latest_year, latest_qi = y, 1
        else:
            latest_year, latest_qi = y, 2
    quarters = ["1Q", "2Q", "3Q", "4Q"]
    cols = []
    yr, qi = latest_year, latest_qi
    for _ in range(16):
        cols.append((str(yr), quarters[qi]))
        qi -= 1
        if qi < 0:
            qi = 3
            yr -= 1
    return cols

TEMPLATE_COLUMNS = _build_template_columns()

# 스타일
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
HEADER_FONT = Font(bold=True, size=11)
TITLE_FONT = Font(bold=True, size=13)
SECTION_FONT = Font(bold=True, size=11)
DATA_FONT = Font(size=10)
UNIT_FONT = Font(size=9, italic=True)
HEADER_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
SECTION_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")


# ──────────────────────────────────────────────
# 재무데이터 엑셀 읽기
# ──────────────────────────────────────────────
def find_input_file(company_name):
    """재무데이터 폴더에서 회사명에 맞는 파일 찾기.
    같은 회사의 파일이 여러 개(예: _2022_2025 구버전 + _2022_2026 신버전)면 최신(mtime)을 선택.
    구 파일을 위치 기반으로 잘못 읽어 컬럼이 밀리는 문제 방지."""
    cands = [f for f in os.listdir(INPUT_DIR)
             if company_name in f and f.endswith(".xlsx") and not f.startswith("~$")]
    if not cands:
        return None
    cands.sort(key=lambda f: os.path.getmtime(os.path.join(INPUT_DIR, f)), reverse=True)
    return os.path.join(INPUT_DIR, cands[0])


def build_period_col_map(ws):
    """재무데이터 시트의 1행 헤더를 파싱해 {(year, quarter): col_num} 맵 생성.

    손익계산서(IS) 시트 헤더가 데이터 위치와 일치하므로 IS 시트를 권장한다
    (재무데이터_엑셀변환.py가 BS 시트 헤더는 한 칸 밀려 쓰는 quirk가 있으나
    데이터 위치는 전 시트에서 동일하므로 IS 헤더 맵을 전 시트에 적용 가능).

    파일 자체 헤더에서 컬럼↔기간을 도출하므로, 파일 생성 시점과 빌드 시점의
    '최신 기간'이 달라도(날짜 drift) 올바른 컬럼을 읽는다. 헤더 파싱 실패 시
    빈 맵을 반환하면 호출부가 TEMPLATE_COLUMNS 위치 기반으로 폴백한다.
    라벨: 'YYYY년말'=(YYYY,'4Q'), 'YYYY년 N분기'=(YYYY,'NQ')."""
    col_map = {}
    if ws is None:
        return col_map
    for c in range(3, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if not v:
            continue
        s = str(v).strip()
        m = re.match(r"(\d{4})년\s*말", s)
        if m:
            col_map[(m.group(1), "4Q")] = c
            continue
        m = re.match(r"(\d{4})년\s*(\d)분기", s)
        if m:
            col_map[(m.group(1), f"{m.group(2)}Q")] = c
    return col_map


def _sort_periods_desc(periods):
    """기간을 최신순(연도 desc, 분기 desc)으로 정렬."""
    q_order = {"4Q": 4, "3Q": 3, "2Q": 2, "1Q": 1}
    return sorted(periods, key=lambda p: (int(p[0]), q_order.get(p[1], 0)), reverse=True)


def detect_periods(ws, col_map=None):
    """재무데이터 시트에서 데이터가 있는 기간 감지.

    col_map(파일 헤더 기반 {period: col})이 주어지면 그 컬럼들로 데이터 유무를
    판정해 최신순으로 반환한다(날짜 drift 면역). 없으면 기존 TEMPLATE_COLUMNS
    위치 기반으로 폴백한다."""
    if col_map:
        present = []
        for period, col_num in col_map.items():
            for r in range(2, min(20, ws.max_row + 1)):
                if ws.cell(row=r, column=col_num).value is not None:
                    present.append(period)
                    break
        return _sort_periods_desc(present)
    periods = []
    for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
        col_num = col_idx + 3  # C열부터
        has_data = False
        for r in range(2, min(20, ws.max_row + 1)):
            if ws.cell(row=r, column=col_num).value is not None:
                has_data = True
                break
        if has_data:
            periods.append(col_key)
    return periods


def choose_period(available_periods):
    """사용자에게 기준 시점 선택하게 함"""
    # 선택 가능한 기간 (최근순)
    choices = []
    for p in available_periods:
        yr, q = p
        choices.append(p)
        if len(choices) >= 8:
            break

    print("\n시점을 선택하세요:")
    for i, (yr, q) in enumerate(choices, 1):
        label = period_label(yr, q)
        print(f"  {i}. {label}")

    while True:
        try:
            sel = int(input("\n번호 입력: ")) - 1
            if 0 <= sel < len(choices):
                return choices[sel]
        except ValueError:
            pass
        except (EOFError, OSError):
            # 비대화형(headless) 환경 — stdin 없음. 무한루프 방지: 최신 시점 자동 선택
            print(f"  [경고] 대화형 입력 불가 환경 → 최신 시점({period_label(*choices[0])}) 자동 선택")
            return choices[0]
        print("올바른 번호를 입력해주세요.")


def build_report_periods(chosen, available_periods):
    """
    선택한 기준 시점으로 보고서 기간 구성:
    - BS/재무비율: 기준시점 + 직전 3개 연간(4Q)  → 4열
    - IS: 기준시점 + [전년동기(분기만)] + 직전 3개 연간(4Q) → 4~5열
    """
    yr, q = chosen

    # 기준시점 이전의 연간(4Q) 기간만 수집 (기준시점 연도 미포함)
    # 기준시점 이전의 연간(4Q) 기간만 수집 (기준시점 자체는 제외 — chosen으로 이미 포함)
    annuals = [p for p in available_periods if p[1] == "4Q" and int(p[0]) < int(yr)]

    # BS 기간: 기준시점 + 직전 연간 3개
    bs_periods = [chosen]
    for p in annuals:
        if len(bs_periods) >= 4:
            break
        bs_periods.append(p)

    # IS/재무비율 기간: 기준시점 + [전년동기] + 연간 3개
    is_periods = [chosen]
    ratio_periods = [chosen]
    if q != "4Q":
        prev_same = (str(int(yr) - 1), q)
        if prev_same in available_periods:
            is_periods.append(prev_same)
            ratio_periods.append(prev_same)
    for p in annuals:
        if p not in is_periods and len(is_periods) < 5:
            is_periods.append(p)
        if p not in ratio_periods and len(ratio_periods) < 5:
            ratio_periods.append(p)

    return bs_periods, is_periods, ratio_periods


def period_label(year, quarter):
    """기간을 표시 라벨로 변환"""
    if quarter == "4Q":
        return f"{year}년"
    q_map = {"1Q": "1분기", "2Q": "2분기", "3Q": "3분기"}
    return f"{year}년 {q_map[quarter]}"


_MONTHS_BY_Q = {"1Q": 3, "2Q": 6, "3Q": 9, "4Q": 12}


def _select_is_comparison_period(is_periods):
    """손익계산서(IS) 비교기간 선택.
    반환: (prev_period or None, is_true_yoy)
    - 전년 동기(동일 분기, 연도-1)가 데이터에 있으면 그것 → is_true_yoy=True (직접 비교 가능)
    - 없으면 직전 연간(4Q) → is_true_yoy=False (누적 N개월 vs 12개월 — 증감률 직접 산출 금지)
    """
    if not is_periods:
        return None, False
    cur = is_periods[0]
    rest = list(is_periods[1:])
    if not rest:
        return None, False
    try:
        cand = (str(int(cur[0]) - 1), cur[1])
    except (ValueError, TypeError):
        cand = None
    if cand and cand in rest:
        return cand, True
    for p in rest:
        if p[1] == "4Q":
            return p, False
    return rest[0], False


def read_sheet_data(ws, periods, col_map=None):
    """
    재무데이터 시트에서 지정 기간의 데이터 읽기.
    col_map(파일 헤더 기반 {period: col})이 주어지면 그 컬럼에서 읽고,
    없으면 TEMPLATE_COLUMNS 위치 기반으로 폴백한다.
    반환: [(label, {period: value}), ...]
    """
    rows = []
    for r in range(2, ws.max_row + 1):
        label = ws.cell(row=r, column=2).value
        if not label:
            continue
        values = {}
        if col_map:
            for period in periods:
                col_num = col_map.get(period)
                if col_num:
                    val = ws.cell(row=r, column=col_num).value
                    if val is not None:
                        values[period] = val
        else:
            for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
                if col_key in periods:
                    val = ws.cell(row=r, column=col_idx + 3).value
                    if val is not None:
                        values[col_key] = val
        rows.append((label, values))
    return rows


def to_millions(val):
    """원 → 백만원 변환 (정수)"""
    if isinstance(val, (int, float)):
        return round(val / 1_000_000)
    return val


def accumulate_is_data(ws, is_data, is_periods, col_map=None):
    """
    손익계산서 분기 데이터를 누적 합산으로 변환.
    재무데이터 엑셀의 IS는 3개월 단위 → 시공사분석에서는 누적 기준 필요.
    - 1Q: 그대로 (1분기 = 누적 1분기)
    - 2Q: 1Q + 2Q
    - 3Q: 1Q + 2Q + 3Q
    - 4Q: 이미 연간 누적이므로 변환 불필요
    col_map(파일 헤더 기반 {period: col})이 주어지면 분기 원본도 그 컬럼에서 읽는다.
    """
    # 누적 변환이 필요한 분기 기간 식별
    quarters_to_accumulate = {}  # {(year, q): [(year, "1Q"), (year, "2Q"), ...]}
    Q_ORDER = ["1Q", "2Q", "3Q", "4Q"]
    for period in is_periods:
        yr, q = period
        q_idx = Q_ORDER.index(q) if q in Q_ORDER else -1
        if q_idx >= 1 and q != "4Q":  # 2Q 또는 3Q
            quarters_to_accumulate[period] = [(yr, Q_ORDER[i]) for i in range(q_idx + 1)]

    if not quarters_to_accumulate:
        return is_data

    # 필요한 분기 데이터를 원본 시트에서 읽기
    all_needed_quarters = set()
    for qs in quarters_to_accumulate.values():
        all_needed_quarters.update(qs)

    raw_quarter_data = {}  # {(label, period): value}
    for r in range(2, ws.max_row + 1):
        label = ws.cell(row=r, column=2).value
        if not label:
            continue
        if col_map:
            for period in all_needed_quarters:
                col_num = col_map.get(period)
                if col_num:
                    val = ws.cell(row=r, column=col_num).value
                    if val is not None and isinstance(val, (int, float)):
                        raw_quarter_data[(label, period)] = val
        else:
            for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
                if col_key in all_needed_quarters:
                    val = ws.cell(row=r, column=col_idx + 3).value
                    if val is not None and isinstance(val, (int, float)):
                        raw_quarter_data[(label, col_key)] = val

    # is_data의 분기 값을 누적 합산으로 교체
    # 단, 비율 행(매출원가율/판관비율 등 '율' 행)은 합산하면 안 됨 (92%+93%+91% ≈ 276% 오류)
    new_is_data = []
    for label, values in is_data:
        new_values = dict(values)
        if _is_ratio_label(label):
            new_is_data.append((label, new_values))
            continue
        for period, quarter_list in quarters_to_accumulate.items():
            if period in new_values:
                missing = [q for q in quarter_list if (label, q) not in raw_quarter_data]
                if missing:
                    # 부분합은 조용히 틀린 값이 됨 → 원본(비누적) 값 유지 + 경고
                    miss_str = ", ".join(period_label(*m) for m in missing)
                    print(f"  [IS 누적 경고] '{label}' {period_label(*period)} 누적에 필요한 "
                          f"분기값 누락({miss_str}) → 원본값 유지")
                    continue
                cum_sum = sum(raw_quarter_data[(label, q)] for q in quarter_list)
                if cum_sum != 0:
                    new_values[period] = cum_sum
        new_is_data.append((label, new_values))

    # 누적 변환된 기간의 비율 행 재계산 (누적 매출원가/판관비 ÷ 누적 매출액)
    _recompute_cumulative_ratio_rows(new_is_data, list(quarters_to_accumulate.keys()))
    return new_is_data


def _is_ratio_label(label):
    """손익계산서 비율 행 여부 — '원가율'/'판관비율' 포함 또는 '율'로 끝나는 라벨."""
    clean = str(label).replace("ㆍ", "").replace("[", "").replace("]", "").replace(" ", "").strip()
    return ("원가율" in clean) or ("판관비율" in clean) or clean.endswith("율")


def _recompute_cumulative_ratio_rows(is_list, accumulated_periods):
    """누적 합산된 기간에 대해 매출원가율·판관비율을 누적값 기준으로 재계산 (in-place).
    매출원가율 = 매출원가누적 / 매출액누적 × 100
    판관비율   = 판매및관리비누적 / 매출액누적 × 100
    분모(매출액) 0 또는 구성값 없음 → 기존 값 유지."""
    if not accumulated_periods:
        return

    def _clean(label):
        return str(label).replace("ㆍ", "").replace("[", "").replace("]", "").replace(" ", "").strip()

    def _find_val(keywords, period):
        # 정확 일치 우선 → 비율 아닌 라벨의 부분 일치
        for kw in keywords:
            for label, values in is_list:
                if _clean(label) == kw:
                    v = values.get(period)
                    if isinstance(v, (int, float)):
                        return v
        for kw in keywords:
            for label, values in is_list:
                clean = _clean(label)
                if kw in clean and not _is_ratio_label(clean):
                    v = values.get(period)
                    if isinstance(v, (int, float)):
                        return v
        return None

    for period in accumulated_periods:
        rev = _find_val(["매출액", "매출"], period)
        cogs = _find_val(["매출원가"], period)
        sga = _find_val(["판매비와관리비", "판매및관리비", "판매관리비", "판관비"], period)
        for label, values in is_list:
            clean = _clean(label)
            if "원가율" in clean:
                if isinstance(rev, (int, float)) and rev != 0 and isinstance(cogs, (int, float)):
                    values[period] = cogs / rev * 100
            elif "판관비율" in clean:
                if isinstance(rev, (int, float)) and rev != 0 and isinstance(sga, (int, float)):
                    values[period] = sga / rev * 100


# ──────────────────────────────────────────────
# 서술문 자동 생성
# ──────────────────────────────────────────────
def _get(data_list, label_keyword, period):
    """데이터 리스트에서 라벨 키워드로 값 찾기.
    우선순위 매칭: 정확 일치 → 접두(startswith) → 포함(contains).
    (예: '사채'가 '유동성사채'/'단기사채'에, '자본총계'가 '부채와자본총계'에
     먼저 매칭되는 오류 방지 — 더 구체적인 일치가 있으면 그것을 우선)"""
    kw = label_keyword.replace(" ", "")
    starts_match = None
    contains_match = None
    for label, values in data_list:
        clean = str(label).replace("ㆍ", "").replace("[", "").replace("]", "").replace(" ", "").strip()
        v = values.get(period)
        if not isinstance(v, (int, float)):
            continue
        if clean == kw:
            return v
        if starts_match is None and clean.startswith(kw):
            starts_match = v
        if contains_match is None and kw in clean:
            contains_match = v
    if starts_match is not None:
        return starts_match
    return contains_match


def _fmt_억(val):
    """원 단위 → 억원 표시 (소수점 없이, 부호 보존)"""
    if val is None:
        return "N/A"
    sign = "-" if val < 0 else ""
    억 = abs(val) / 100_000_000
    if 억 >= 10000:
        return f"{sign}{abs(val)/1_000_000_000_000:.2f}조 원"
    return f"{sign}{round(억):,}억 원"


def _fmt_백만(val):
    """원 단위 → 백만원 표시"""
    if val is None:
        return "N/A"
    return f"{round(val/1_000_000):,}백만원"


def _updown(cur, prev):
    """상승/하락 판별"""
    if cur is None or prev is None:
        return "변동"
    return "상승" if cur > prev else ("하락" if cur < prev else "유지")


def generate_section2_narrative(company_name, bs_data, is_data, bs_periods, is_periods, business_sections=None):
    """시트2 서술문: 매출액/영업이익 + 자산/부채 분석
    business_sections: 사업보고서_파싱.fetch_business_sections() 결과 (선택)
    """
    texts = []
    cur_p = is_periods[0] if is_periods else None
    prev_p = is_periods[1] if len(is_periods) > 1 else None
    cur_label = period_label(*cur_p) if cur_p else ""
    prev_label = period_label(*prev_p) if prev_p else ""

    # 비교 시점 성격 판별: 진짜 전년 동기(분기)인지, 직전 연간인지에 따라 표현 결정
    # (전년 동기 데이터가 없으면 is_periods[1]은 직전 연간(4Q)이 됨 — '전년 동기'로
    #  잘못 표기하지 않도록 실제 비교기간 라벨을 사용)
    is_true_yoy = False
    if cur_p and prev_p:
        try:
            is_true_yoy = (prev_p[1] == cur_p[1]
                           and int(prev_p[0]) == int(cur_p[0]) - 1)
        except (ValueError, TypeError):
            is_true_yoy = False
    if not prev_p:
        prev_ref = "전기"
    elif is_true_yoy:
        prev_ref = "전년" if cur_p[1] == "4Q" else "전년 동기"
    elif prev_p[1] == "4Q":
        prev_ref = f"직전 연간({prev_label})"
    else:
        prev_ref = f"비교기간({prev_label})"

    # ── 1) 매출액 및 영업이익 ──
    revenue_cur = _get(is_data, "매출액", cur_p)
    revenue_prev = _get(is_data, "매출액", prev_p) if prev_p else None
    op_cur = _get(is_data, "영업이익", cur_p)
    op_prev = _get(is_data, "영업이익", prev_p) if prev_p else None
    cost_ratio_cur = _get(is_data, "매출원가율", cur_p)
    cost_ratio_prev = _get(is_data, "매출원가율", prev_p) if prev_p else None
    net_cur = _get(is_data, "당기순이익", cur_p)

    # 매출총이익 / 판관비 (라벨 변형 대응)
    gross_cur = _get(is_data, "매출총이익", cur_p)
    gross_prev = _get(is_data, "매출총이익", prev_p) if prev_p else None
    sga_cur = (_get(is_data, "판매비와관리비", cur_p)
               or _get(is_data, "판매및관리비", cur_p)
               or _get(is_data, "판매관리비", cur_p))
    sga_prev = None
    if prev_p:
        sga_prev = (_get(is_data, "판매비와관리비", prev_p)
                    or _get(is_data, "판매및관리비", prev_p)
                    or _get(is_data, "판매관리비", prev_p))

    # 사업보고서 데이터
    sales_summary = None
    order_backlog_million = None
    top_orders = []
    if business_sections:
        from 사업보고서_파싱 import summarize_sales
        sales_summary = summarize_sales(business_sections.get("sales_table", []))
        if business_sections.get("order_backlog"):
            order_backlog_million = business_sections["order_backlog"].get("total")
        top_orders = business_sections.get("top_orders", [])

    # ── 단락1: 매출 변화 + 사업부문 분석 + 손익 + 수주잔고 ──
    para1 = "1) 매출액 및 영업이익\n\n"
    sentences = []

    # 1. 매출액 변화 (시점 표현 자연스럽게)
    cur_label_natural = cur_label  # "2025년" or "2025년 3분기"
    if cur_p and cur_p[1] != "4Q":
        cur_label_natural = f"{cur_p[0]}년 {cur_p[1].replace('Q','분기')}"

    if revenue_cur is not None:
        s = f"{cur_label_natural} 기준 시공사의 연결 매출액은 {_fmt_억(revenue_cur)}으로"
        if revenue_prev is not None:
            diff = revenue_cur - revenue_prev
            pct = abs(diff) / abs(revenue_prev) * 100 if revenue_prev else 0
            direction = "감소" if diff < 0 else "증가"
            s += f", {prev_ref}({_fmt_억(revenue_prev)}) 대비 {_fmt_억(abs(diff))} {direction}(" \
                 f"{'-' if diff < 0 else '+'}{pct:.1f}%)하였습니다"
        sentences.append(s + ".")

    # 2. 매출 변화 원인 — 사업부문별 변화 분석
    if sales_summary and sales_summary.get("segment_changes"):
        changes = sales_summary["segment_changes"]
        # 가장 크게 감소한 부문
        biggest_decrease = next((c for c in changes if c["diff"] < 0), None)
        biggest_increase = next((c for c in changes if c["diff"] > 0), None)
        # 매출 감소 케이스
        if revenue_cur is not None and revenue_prev is not None and revenue_cur < revenue_prev:
            if biggest_decrease and abs(biggest_decrease["diff"]) > 0:
                seg = biggest_decrease["segment"]
                s = f"매출 감소는 {seg} 부문이 {_fmt_억(biggest_decrease['cur']*1e6)}으로 " \
                    f"전년 동기({_fmt_억(biggest_decrease['prev']*1e6)}) 대비 " \
                    f"{_fmt_억(abs(biggest_decrease['diff'])*1e6)} 감소({biggest_decrease['pct']:+.1f}%)하며 " \
                    f"전체 매출 감소의 핵심 요인으로 작용하였습니다."
                sentences.append(s)
                # 건설업 특유 추론
                if any(kw in seg for kw in ("건축", "주택")):
                    sentences.append(
                        "이는 신규 착공 물량 감소와 분양 위축이 건설업 특성상 일정 시차를 두고 "
                        "기성 매출에 반영되는 업황 특성에 따른 결과로 판단됩니다."
                    )
            if biggest_increase and abs(biggest_increase["diff"]) > 0 and biggest_increase["pct"] >= 10:
                seg = biggest_increase["segment"]
                sentences.append(
                    f"한편 {seg} 부문은 {_fmt_억(biggest_increase['cur']*1e6)}으로 "
                    f"전년 동기 대비 {biggest_increase['pct']:+.1f}% 성장하며 "
                    f"감소 부문의 부진을 일부 상쇄하였습니다."
                )
        # 매출 증가 케이스
        elif revenue_cur is not None and revenue_prev is not None and revenue_cur > revenue_prev:
            if biggest_increase and biggest_increase["pct"] >= 5:
                seg = biggest_increase["segment"]
                sentences.append(
                    f"매출 증가는 {seg} 부문이 {_fmt_억(biggest_increase['cur']*1e6)}으로 "
                    f"전년 동기 대비 {biggest_increase['pct']:+.1f}% 성장한 데 기인한 것으로 분석됩니다."
                )

    # 3. 매출총이익 + 영업이익 변화
    op_text_parts = []
    if gross_cur is not None and gross_prev is not None:
        diff = gross_cur - gross_prev
        if abs(diff) > 0:
            if gross_cur < 0 and gross_prev < 0:
                # 양기간 모두 손실 — '증가/감소' 대신 손실 폭 확대/축소로 서술
                trend = "확대" if abs(gross_cur) > abs(gross_prev) else "축소"
                op_text_parts.append(
                    f"{cur_label_natural} 누적 매출총손실은 {_fmt_억(abs(gross_cur))}으로 "
                    f"{prev_ref}(매출총손실 {_fmt_억(abs(gross_prev))}) 대비 손실 폭이 {trend}되었으며"
                )
            else:
                pct = abs(diff) / abs(gross_prev) * 100 if gross_prev else 0
                direction = "감소" if diff < 0 else "증가"
                op_text_parts.append(
                    f"{cur_label_natural} 누적 매출총이익은 {_fmt_억(gross_cur)}으로 "
                    f"{prev_ref}({_fmt_억(gross_prev)}) 대비 {_fmt_억(abs(diff))} {direction}"
                    f"({'-' if diff < 0 else '+'}{pct:.1f}%)하였으며"
                )

    if op_cur is not None:
        if op_prev is not None:
            diff = op_cur - op_prev
            # 흑자/적자 전환
            if op_prev < 0 and op_cur > 0:
                op_text_parts.append(
                    f"영업이익은 {_fmt_억(op_cur)}으로 {prev_ref} {_fmt_억(abs(op_prev))} 손실에서 흑자 전환하였습니다"
                )
            elif op_prev > 0 and op_cur < 0:
                op_text_parts.append(
                    f"영업이익은 {_fmt_억(abs(op_cur))} 손실을 기록하며 "
                    f"{prev_ref} {_fmt_억(op_prev)} 흑자에서 적자 전환하였습니다"
                )
            elif op_prev < 0 and op_cur < 0:
                # 양기간 모두 영업손실 — 손실 폭 확대/축소로 서술
                if abs(op_cur) > abs(op_prev):
                    trend = "확대되었습니다"
                elif abs(op_cur) < abs(op_prev):
                    trend = "축소되었습니다"
                else:
                    trend = "유사한 수준을 유지하였습니다"
                op_text_parts.append(
                    f"영업손실 {_fmt_억(abs(op_cur))}으로 {prev_ref}(영업손실 {_fmt_억(abs(op_prev))}) 대비 "
                    f"손실 폭이 {trend}"
                )
            else:
                pct = abs(diff) / abs(op_prev) * 100 if op_prev else 0
                direction = "감소" if diff < 0 else "증가"
                op_text_parts.append(
                    f"영업이익은 {_fmt_억(op_cur)}으로 {prev_ref}({_fmt_억(op_prev)}) 대비 "
                    f"{_fmt_억(abs(diff))} {direction}({'-' if diff < 0 else '+'}{pct:.1f}%)하였습니다"
                )
        else:
            op_text_parts.append(f"영업이익은 {_fmt_억(op_cur)}을 기록하였습니다")
    if op_text_parts:
        sentences.append(", ".join(op_text_parts) + ".")

    # 4. 영업이익 변화 원인 분해 (매출원가율 vs 판관비)
    if cost_ratio_cur is not None and cost_ratio_prev is not None and isinstance(cost_ratio_cur, (int, float)):
        diff_cr = cost_ratio_cur - cost_ratio_prev
        if abs(diff_cr) >= 0.3:
            direction = "악화" if diff_cr > 0 else "개선"
            cr_text = f"매출원가율은 {prev_ref} {cost_ratio_prev:.1f}%에서 {cost_ratio_cur:.1f}%로 {direction}되었습니다"
            # 영업이익 변화와 매출원가율 변화가 반대 방향이면 → 판관비 분석
            sga_changed = False
            if sga_cur is not None and sga_prev is not None and sga_prev > 0:
                sga_diff = sga_cur - sga_prev
                sga_pct = abs(sga_diff) / abs(sga_prev) * 100
                # 판관비 증가 +10% 이상이면 코멘트
                if sga_pct >= 10:
                    sga_dir = "증가" if sga_diff > 0 else "감소"
                    cr_text += f". 한편 판매비와관리비는 {_fmt_억(sga_cur)}으로 {prev_ref}({_fmt_억(sga_prev)}) 대비 " \
                               f"{sga_pct:.1f}% {sga_dir}하였습니다"
                    if sga_diff > 0 and op_cur is not None and op_prev is not None and op_cur < op_prev:
                        cr_text += f". 매출원가율 {direction}에도 불구하고 영업이익이 감소한 것은 " \
                                   "판관비 증가가 주요 원인으로 작용한 결과로 판단됩니다"
                    sga_changed = True
            if not sga_changed:
                if direction == "개선":
                    cr_text += ". 이는 과거 고원가 구간에 착공된 프로젝트 비중이 점진적으로 축소된 데 따른 영향으로 판단됩니다"
                else:
                    cr_text += ". 이는 원자재 가격 상승 및 일부 현장의 공사비 증가가 반영된 결과로 보입니다"
            sentences.append(cr_text + ".")

    # 5. 당기순이익
    if net_cur is not None:
        if net_cur < 0:
            sentences.append(f"당기순이익은 {_fmt_억(abs(net_cur))} 손실을 기록하였습니다.")
        else:
            sentences.append(f"당기순이익은 {_fmt_억(net_cur)}을 기록하였습니다.")

    # 6. 수주잔고 + 주요 프로젝트 → 향후 매출 가시성
    if order_backlog_million:
        backlog_won = order_backlog_million * 1_000_000
        s = f"한편 {cur_label_natural} 기준 건설계약 수주잔고는 {_fmt_억(backlog_won)} 수준으로"
        if revenue_cur is not None and revenue_cur > 0:
            # 1~3Q 기준 매출은 N개월 누적치 → 연환산 후 배율 산출
            _q_elapsed = {"1Q": 1, "2Q": 2, "3Q": 3, "4Q": 4}.get(cur_p[1], 4) if cur_p else 4
            annualized_rev = revenue_cur * 4 / _q_elapsed
            cover_years = backlog_won / annualized_rev
            if _q_elapsed < 4:
                s += f", 연환산 매출 대비 약 {cover_years:.1f}배 (당기 누적 매출 기준 연환산) 수준의 일감을 확보하고 있어 " \
                     f"중기적 매출 가시성이 유지되고 있는 것으로 판단됩니다"
            else:
                s += f", 연간 매출 대비 약 {cover_years:.1f}배 수준의 일감을 확보하고 있어 " \
                     f"중기적 매출 가시성이 유지되고 있는 것으로 판단됩니다"
        s += "."
        sentences.append(s)

    # 주요 프로젝트 (수주잔고 유무와 무관하게 디폴트 표시)
    if top_orders:
        top_names = [p["name"] for p in top_orders[:5]]
        if order_backlog_million:
            # 수주잔고 멘트와 자연스럽게 연결
            sentences.append(
                f"주요 진행 프로젝트로는 {', '.join(top_names)} 등이 있으며, "
                f"이들 프로젝트의 공정 진행에 따른 안정적인 기성 매출 인식이 기대됩니다."
            )
        else:
            # 수주잔고 없을 때 단독 멘트
            sentences.append(
                f"한편 시공사가 진행 중인 주요 프로젝트로는 {', '.join(top_names)} 등이 있으며, "
                f"이들 프로젝트의 공정 진행에 따른 매출 인식이 향후 외형을 뒷받침할 것으로 판단됩니다."
            )

    para1 += " ".join(sentences)
    texts.append(para1)

    # ── 2) 자산총계 및 부채총계 ──
    bs_cur = bs_periods[0] if bs_periods else None
    # 직전 비교 시점: 분기 선택 시 → 직전 연말, 4Q 선택 시 → 전년 연말
    bs_prev = None
    if bs_cur:
        cur_yr, cur_q = bs_cur
        if cur_q == "4Q":
            bs_prev = (str(int(cur_yr) - 1), "4Q")
        else:
            bs_prev = (str(int(cur_yr) - 1), "4Q")  # 분기여도 비교는 전년 연말과
    bs_cur_label = period_label(*bs_cur) if bs_cur else ""
    bs_prev_label = period_label(*bs_prev) if bs_prev else ""

    # 수주 변화 분석 데이터
    order_changes = None
    if business_sections:
        order_changes = business_sections.get("order_changes")

    # 다중 라벨 매칭 헬퍼
    def _get_multi(labels, period):
        for lab in labels:
            v = _get(bs_data, lab, period)
            if v is not None:
                return v
        return None

    # 핵심 항목 (당기/전기)
    asset_cur = _get(bs_data, "자산총계", bs_cur)
    asset_prev = _get(bs_data, "자산총계", bs_prev) if bs_prev else None
    cur_asset = _get(bs_data, "유동자산", bs_cur)
    cur_asset_prev = _get(bs_data, "유동자산", bs_prev) if bs_prev else None
    ncur_asset = _get(bs_data, "비유동자산", bs_cur)
    liab_cur = _get(bs_data, "부채총계", bs_cur)
    liab_prev = _get(bs_data, "부채총계", bs_prev) if bs_prev else None
    cur_liab = _get(bs_data, "유동부채", bs_cur)
    ncur_liab = _get(bs_data, "비유동부채", bs_cur)
    equity_cur = _get(bs_data, "자본총계", bs_cur)
    equity_prev = _get(bs_data, "자본총계", bs_prev) if bs_prev else None

    # 운전자본 항목 (라벨 변형 대응)
    cash_cur = _get_multi(["현금및현금성자산"], bs_cur)
    cash_prev = _get_multi(["현금및현금성자산"], bs_prev) if bs_prev else None

    # 매출채권 (단순 매출채권 우선, 없으면 매출채권및기타채권)
    ar_cur = (_get_multi(["매출채권 및 기타유동채권", "매출채권 및 기타채권",
                           "매출채권및기타채권", "유동매출채권"], bs_cur)
              or _get_multi(["매출채권"], bs_cur))
    ar_prev = None
    if bs_prev:
        ar_prev = (_get_multi(["매출채권 및 기타유동채권", "매출채권 및 기타채권",
                                "매출채권및기타채권", "유동매출채권"], bs_prev)
                   or _get_multi(["매출채권"], bs_prev))

    # 미청구공사 (계약자산 포함)
    unbilled_cur = _get_multi(["미청구공사", "단기미청구공사", "유동계약자산", "계약자산", "미청구공사미수"], bs_cur)
    unbilled_prev = _get_multi(["미청구공사", "단기미청구공사", "유동계약자산", "계약자산", "미청구공사미수"], bs_prev) if bs_prev else None

    # 재고자산
    inventory_cur = _get_multi(["재고자산"], bs_cur)
    inventory_prev = _get_multi(["재고자산"], bs_prev) if bs_prev else None

    # 선수금 / 계약부채
    advance_cur = _get_multi(["공사및분양선수금", "분양선수금", "유동 계약부채", "계약부채", "선수금"], bs_cur)
    advance_prev = _get_multi(["공사및분양선수금", "분양선수금", "유동 계약부채", "계약부채", "선수금"], bs_prev) if bs_prev else None

    # 초과청구공사
    overbill_cur = _get_multi(["초과청구공사", "단기초과청구공사"], bs_cur)
    overbill_prev = _get_multi(["초과청구공사", "단기초과청구공사"], bs_prev) if bs_prev else None

    # 단기차입금 (사채 포함 / 별도 다양)
    st_borrow_cur = _get_multi([
        "단기차입금 및 사채", "단기차입금및유동성장기부채", "단기차입금및사채",
        "유동 차입금(사채 포함)", "유동성장기차입금", "유동성장기차입금 및 사채",
        "단기차입금", "단기금융부채"
    ], bs_cur)
    st_borrow_prev = None
    if bs_prev:
        st_borrow_prev = _get_multi([
            "단기차입금 및 사채", "단기차입금및유동성장기부채", "단기차입금및사채",
            "유동 차입금(사채 포함)", "유동성장기차입금", "유동성장기차입금 및 사채",
            "단기차입금", "단기금융부채"
        ], bs_prev)

    # 장기차입금 (사채 포함)
    lt_borrow_cur = _get_multi([
        "장기차입금 및 사채", "장기차입금및사채", "비유동성 기타 차입금",
        "장기차입금", "장기금융부채"
    ], bs_cur)
    lt_borrow_prev = None
    if bs_prev:
        lt_borrow_prev = _get_multi([
            "장기차입금 및 사채", "장기차입금및사채", "비유동성 기타 차입금",
            "장기차입금", "장기금융부채"
        ], bs_prev)

    # 사채
    bond_cur = _get_multi(["사채"], bs_cur)
    bond_prev = _get_multi(["사채"], bs_prev) if bs_prev else None

    def _chg_text(cur, prev, label="", as_short=False):
        """{label}는 X로 전기({prev}) 대비 Y억 증가/감소(±%)했습니다 형태"""
        if cur is None:
            return ""
        if prev is None:
            return f"{label} {_fmt_억(cur)}"
        diff = cur - prev
        if diff == 0 or prev == 0:
            return f"{label} {_fmt_억(cur)} (전기 동수준)"
        pct = abs(diff) / abs(prev) * 100
        direction = "감소" if diff < 0 else "증가"
        sign = "-" if diff < 0 else "+"
        if as_short:
            return f"{label} {_fmt_억(cur)} ({sign}{pct:.1f}%)"
        return f"{label}는 {_fmt_억(cur)}으로 전기({_fmt_억(prev)}) 대비 {_fmt_억(abs(diff))} {direction}({sign}{pct:.1f}%)"

    def _josa(word, jong, eum):
        """받침 유무에 따른 조사 선택. jong=받침있음, eum=받침없음"""
        if not word:
            return eum
        last = word[-1]
        if "가" <= last <= "힣":
            code = (ord(last) - ord("가")) % 28
            return jong if code != 0 else eum
        return eum

    para2 = "2) 자산총계 및 부채총계\n\n"
    bs_sentences = []

    # ── A. 자산 변화 ──
    if asset_cur is not None and asset_prev is not None:
        diff = asset_cur - asset_prev
        pct = abs(diff) / abs(asset_prev) * 100
        direction = "감소" if diff < 0 else "증가"
        s = (f"{bs_cur_label} 말 기준 시공사의 연결 자산총계는 {_fmt_억(asset_cur)}으로 "
             f"{bs_prev_label} 말({_fmt_억(asset_prev)}) 대비 약 {pct:.1f}% {direction}하였")
        # 유동자산 변화 함께
        if cur_asset is not None and cur_asset_prev is not None:
            cur_diff = cur_asset - cur_asset_prev
            cur_pct = abs(cur_diff) / abs(cur_asset_prev) * 100 if cur_asset_prev else 0
            cur_direction = "감소" if cur_diff < 0 else "증가"
            s += f"으며, 유동자산은 {_fmt_억(cur_asset)}으로 전기 말 대비 약 {cur_pct:.1f}% {cur_direction}하였습니다"
        else:
            s += "습니다"
        bs_sentences.append(s + ".")

    # ── B. 운전자본 항목 변화 분석 (매출채권/미청구공사/재고자산) ──
    def _calc_change(cur, prev):
        """변화율 계산. 비정상 케이스(전기값이 너무 작음) 필터링."""
        if cur is None or prev is None or prev == 0:
            return None
        # 전기값이 너무 작으면 (당기의 5% 미만) 의미있는 비교 어려움 → None
        if abs(prev) < abs(cur) * 0.05 and abs(cur) > 1e10:
            return None
        return (cur - prev) / abs(prev) * 100

    ar_pct = _calc_change(ar_cur, ar_prev)
    unbilled_pct = _calc_change(unbilled_cur, unbilled_prev)
    inv_pct = _calc_change(inventory_cur, inventory_prev)

    # 수주 변화에서 프로젝트 멘트 헬퍼
    def _project_mention(context="general", max_names=3):
        """order_changes에서 맥락에 맞는 프로젝트 언급 텍스트 생성.
        context: "ar_increase"(매출채권↑), "unbilled"(미청구), "borrowing"(차입↑),
                 "advance_decrease"(선수금↓), "general"
        """
        if not order_changes:
            return ""
        names = []
        if context == "ar_increase":
            # 신규 대형 프로젝트 + 잔액 큰 프로젝트
            for p in order_changes.get("new_projects", [])[:2]:
                names.append(p["name"])
            for p in order_changes.get("top_by_balance", [])[:3]:
                if p["name"] not in names:
                    names.append(p["name"])
        elif context == "unbilled":
            # 잔액 증가 프로젝트 (공정 초중반) + 신규 프로젝트
            for p in order_changes.get("increased", [])[:2]:
                names.append(p["name"])
            for p in order_changes.get("new_projects", [])[:2]:
                if p["name"] not in names:
                    names.append(p["name"])
            if not names:
                for p in order_changes.get("top_by_balance", [])[:3]:
                    names.append(p["name"])
        elif context == "borrowing":
            # 신규 대형 프로젝트 (자금 소요)
            for p in order_changes.get("new_projects", [])[:2]:
                names.append(p["name"])
            for p in order_changes.get("top_by_balance", [])[:3]:
                if p["name"] not in names:
                    names.append(p["name"])
        elif context == "advance_decrease":
            # 잔액 감소 프로젝트 (공정 후반)
            for p in order_changes.get("decreased", [])[:2]:
                names.append(p["name"])
            if not names:
                for p in order_changes.get("top_by_balance", [])[:3]:
                    names.append(p["name"])
        else:
            for p in order_changes.get("top_by_balance", [])[:3]:
                names.append(p["name"])
        if not names:
            return ""
        return ", ".join(names[:max_names]) + " 등"

    # 매출채권 변화
    if ar_pct is not None and abs(ar_pct) >= 5:
        josa_ar = _josa("매출채권", "이", "가")
        direction = "증가" if ar_pct > 0 else "감소"
        s = (f"유동자산 내 매출채권{josa_ar} {_fmt_억(ar_cur)}으로 "
             f"전기 말({_fmt_억(ar_prev)}) 대비 약 {abs(ar_pct):.1f}% {direction}")
        if ar_pct > 20:
            proj = _project_mention("ar_increase")
            if proj:
                s += (f"하며 두드러진 변화를 보였는데, 이는 {proj} "
                      f"대형 프로젝트의 본격적 진행에 따른 "
                      f"청구·수금 확대 효과 또는 준공을 앞둔 주택 현장의 입주잔금 회수 지연이 반영된 결과로 분석됩니다")
            else:
                s += ("하며 두드러진 변화를 보였는데, 이는 신규 수주한 대형 프로젝트의 본격적 진행에 따른 "
                      "청구·수금 확대 효과 또는 준공을 앞둔 주택 현장의 입주잔금 회수 지연이 반영된 결과로 분석됩니다")
        elif ar_pct > 0:
            proj = _project_mention("ar_increase")
            if proj:
                s += f"하였으며, {proj} 주요 현장의 청구·수금 확대 또는 회수 지연 영향이 반영된 것으로 보입니다"
            else:
                s += "하였으며, 진행 현장의 청구·수금 확대 또는 회수 지연 영향이 반영된 것으로 보입니다"
        else:
            s += "하며 회수가 진행되는 모습입니다"
        bs_sentences.append(s + ".")

    # 미청구공사 변화
    if unbilled_pct is not None and abs(unbilled_pct) >= 10:
        josa_un = _josa("미청구공사", "이", "가")
        proj = _project_mention("unbilled")
        if unbilled_pct < 0:
            s = (f"건설업의 대표적 유동성 리스크 지표인 미청구공사{josa_un} {_fmt_억(unbilled_cur)}으로 "
                 f"전기 말({_fmt_억(unbilled_prev)}) 대비 약 {abs(unbilled_pct):.1f}% 감소하며 "
                 f"개선세를 보였습니다.")
            if proj:
                s += (f" 이는 {proj} 주요 현장에서 불확실한 계약자산이 확정된 매출채권으로 전환되거나 "
                      f"현금화되는 과정이 원활하게 진행되어 운전자본 관리 효율성이 향상되었음을 시사합니다")
            else:
                s += (" 이는 불확실한 계약자산이 확정된 매출채권으로 전환되거나 "
                      "현금화되는 과정이 원활하게 진행되어 운전자본 관리 효율성이 향상되었음을 시사합니다")
        else:
            s = (f"미청구공사{josa_un} {_fmt_억(unbilled_cur)}으로 "
                 f"전기 말({_fmt_억(unbilled_prev)}) 대비 약 {abs(unbilled_pct):.1f}% 증가하였으며, ")
            if proj:
                s += (f"이는 {proj} 주요 현장에서 기성 인식과 청구 시점의 차이가 확대된 영향으로 해석됩니다")
            else:
                s += "이는 진행 현장에서 기성 인식과 청구 시점의 차이가 확대된 영향으로 해석됩니다"
        bs_sentences.append(s + ".")

    # 재고자산 변화
    if inv_pct is not None and abs(inv_pct) >= 10:
        josa_inv = _josa("재고자산", "이", "가")
        if inv_pct > 0:
            s = (f"재고자산{josa_inv} {_fmt_억(inventory_cur)}으로 "
                 f"전기 말({_fmt_억(inventory_prev)}) 대비 약 {abs(inv_pct):.1f}% 증가하였으며, "
                 f"이는 자체사업 추진 과정에서 용지 확보 및 미완성공사 진행이 확대된 결과 또는 "
                 f"미분양 현장의 재고 누적이 반영된 것으로 분석됩니다. 향후 분양 성과 및 사업 진행 "
                 f"속도에 따라 재고 부담의 해소 여부를 점검할 필요가 있습니다")
        else:
            s = (f"재고자산{josa_inv} {_fmt_억(inventory_cur)}으로 "
                 f"전기 말({_fmt_억(inventory_prev)}) 대비 약 {abs(inv_pct):.1f}% 감소하였으며, "
                 f"이는 사업 추진 과정에서 재고가 점진적으로 소진되거나 사용목적 자산으로 대체된 영향으로 보입니다")
        bs_sentences.append(s + ".")
    elif inventory_cur is not None and inv_pct is not None and abs(inv_pct) < 10:
        bs_sentences.append(
            f"재고자산은 {_fmt_억(inventory_cur)} 수준으로 안정적으로 관리되고 있어 "
            f"미분양에 따른 재고 적체 부담은 제한적인 것으로 판단됩니다."
        )

    # ── C. 현금및현금성자산 변화 ──
    if cash_cur is not None and cash_prev is not None and cash_prev != 0:
        cash_pct = (cash_cur - cash_prev) / abs(cash_prev) * 100
        if abs(cash_pct) >= 10:
            direction = "감소" if cash_pct < 0 else "증가"
            s = (f"한편 현금및현금성자산은 {_fmt_억(cash_cur)}으로 "
                 f"전기 말({_fmt_억(cash_prev)}) 대비 약 {abs(cash_pct):.1f}% {direction}하였")
            if cash_pct < 0:
                s += "으며, 운전자본성 자산 확대에 따른 현금 유입 시점 지연이 영향을 미친 것으로 보입니다"
            else:
                s += "습니다"
            bs_sentences.append(s + ".")

    # ── D. 부채 변화 ──
    if liab_cur is not None and liab_prev is not None:
        diff = liab_cur - liab_prev
        pct = abs(diff) / abs(liab_prev) * 100 if liab_prev else 0
        direction = "감소" if diff < 0 else "증가"
        s = f"부채 측면에서는 부채총계가 {_fmt_억(liab_prev)}에서 {_fmt_억(liab_cur)}으로 약 {pct:.1f}% {direction}하였"

        # 선수금 + 초과청구공사 변화 (계약부채 분석)
        contract_changes = []
        if advance_cur is not None and advance_prev is not None and advance_prev != 0:
            ad_pct = (advance_cur - advance_prev) / abs(advance_prev) * 100
            if abs(ad_pct) >= 5:
                contract_changes.append(("공사및분양선수금", ad_pct))
        if overbill_cur is not None and overbill_prev is not None and overbill_prev != 0:
            ob_pct = (overbill_cur - overbill_prev) / abs(overbill_prev) * 100
            if abs(ob_pct) >= 5:
                contract_changes.append(("초과청구공사", ob_pct))

        if contract_changes:
            parts = []
            for name, pct in contract_changes:
                josa = _josa(name, "이", "가")
                parts.append(f"{name}{josa} 약 {abs(pct):.1f}% {'감소' if pct < 0 else '증가'}")
            s += "는데, 이는 " + ", ".join(parts) + "한 영향이 작용한 결과입니다"
            # 추론
            if all(p < 0 for _, p in contract_changes):
                proj = _project_mention("advance_decrease")
                if proj:
                    s += (f". 이는 {proj} 대형 프로젝트들이 중·후반 공정 단계에 진입하면서, "
                          "과거 공정 초기 단계에서 인식되었던 선수금 및 초과청구 항목이 "
                          "기성 매출 인식에 따라 점진적으로 해소되고 있음을 나타냅니다")
                else:
                    s += (". 이는 진행 중인 대형 프로젝트들이 중·후반 공정 단계에 진입하면서, "
                          "과거 공정 초기 단계에서 인식되었던 선수금 및 초과청구 항목이 "
                          "기성 매출 인식에 따라 점진적으로 해소되고 있음을 나타냅니다")
        else:
            s += "습니다"
        bs_sentences.append(s + ".")

    # ── E. 차입금 변화 (단기/장기/사채 종합 분석) ──
    st_pct = _calc_change(st_borrow_cur, st_borrow_prev)
    lt_pct = _calc_change(lt_borrow_cur, lt_borrow_prev)
    bond_pct = _calc_change(bond_cur, bond_prev)

    borrow_changes = []
    if st_pct is not None and abs(st_pct) >= 15:
        borrow_changes.append(("단기차입금", st_borrow_cur, st_borrow_prev, st_pct))
    if lt_pct is not None and abs(lt_pct) >= 15:
        borrow_changes.append(("장기차입금", lt_borrow_cur, lt_borrow_prev, lt_pct))
    if bond_pct is not None and abs(bond_pct) >= 15:
        borrow_changes.append(("사채", bond_cur, bond_prev, bond_pct))

    if borrow_changes:
        # 케이스 0: 단기차입 큰 감소 + 장기차입 큰 증가 → 만기 차환 (단기→장기)
        if (st_pct is not None and st_pct < -15 and lt_pct is not None and lt_pct > 10):
            s = (f"차입 구조 측면에서는 단기차입금이 {_fmt_억(st_borrow_cur)}으로 약 {abs(st_pct):.1f}% 감소하는 "
                 f"반면, 장기차입금은 {_fmt_억(lt_borrow_cur)}으로 약 {abs(lt_pct):.1f}% 증가하였습니다. "
                 f"이는 만기 도래한 단기 차입을 장기 구조로 차환하면서 차입 만기 구조의 안정성을 "
                 f"제고한 결과로 해석됩니다")
            bs_sentences.append(s + ".")
        # 케이스 1: 사채 감소 + 단기차입 증가 → 만기 차환
        elif bond_pct is not None and bond_pct < -10 and st_pct is not None and st_pct > 10:
            s = (f"한편 차입 구조 측면에서는 사채가 {_fmt_억(bond_cur)}으로 전기 말({_fmt_억(bond_prev)}) "
                 f"대비 약 {abs(bond_pct):.1f}% 감소하는 대신, 단기차입금이 {_fmt_억(st_borrow_cur)}으로 "
                 f"전기 말({_fmt_억(st_borrow_prev)}) 대비 약 {abs(st_pct):.1f}% 증가하였습니다. "
                 f"이는 만기도래 사채의 상환 중심으로 자금 흐름이 진행되며 단기차입이 병행된 모습으로, "
                 f"단기차입금 만기·금리 관리의 중요성이 높아진 것으로 판단됩니다")
            bs_sentences.append(s + ".")
        # 케이스 2: 단기 + 장기 모두 큰 폭 증가 → 사업비 조달 / PF
        elif st_pct is not None and st_pct > 15 and lt_pct is not None and lt_pct > 15:
            proj = _project_mention("borrowing")
            s = (f"차입금 측면에서는 단기차입금이 {_fmt_억(st_borrow_cur)}으로 약 {abs(st_pct):.1f}% 확대되고, "
                 f"장기차입금도 {_fmt_억(lt_borrow_cur)}으로 약 {abs(lt_pct):.1f}% 증가하면서 "
                 f"전반적으로 차입 부담이 확대되었습니다.")
            if proj:
                s += (f" 이는 {proj} 대형 프로젝트 관련 사업비 집행이 이어지는 "
                      f"가운데, 매출채권 및 운전자본성 자산 부담 동반 확대로 외부자금 의존도가 높아진 영향으로 해석됩니다")
            else:
                s += (" 이는 자체사업·개발사업 중심의 사업비 집행이 이어지는 "
                      "가운데, 매출채권 및 운전자본성 자산 부담 동반 확대로 외부자금 의존도가 높아진 영향으로 해석됩니다")
            bs_sentences.append(s + ".")
        # 케이스 3: 단기차입만 큰 폭 증가 → 운전자본 보완
        elif st_pct is not None and st_pct > 15:
            proj = _project_mention("borrowing")
            s = (f"반면 단기차입금은 {_fmt_억(st_borrow_cur)}으로 "
                 f"전기 말({_fmt_억(st_borrow_prev)}) 대비 약 {abs(st_pct):.1f}% 증가하였는데, ")
            if proj:
                s += (f"이는 {proj} 주요 현장의 공정 진행에 따른 운전자본성 자산이 확대되면서 "
                      f"영업활동 현금흐름 부담이 커진 가운데 이를 보완하기 위한 단기 유동성 조달이 병행된 영향으로 해석됩니다")
            else:
                s += ("이는 운전자본성 자산이 확대되면서 영업활동 현금흐름 부담이 커진 가운데 "
                      "이를 보완하기 위한 단기 유동성 조달이 병행된 영향으로 해석됩니다")
            bs_sentences.append(s + ".")
        # 케이스 4: 장기차입만 증가 → 사업비 조달
        elif lt_pct is not None and lt_pct > 15:
            proj = _project_mention("borrowing")
            s = (f"장기차입금이 {_fmt_억(lt_borrow_cur)}으로 "
                 f"전기 말({_fmt_억(lt_borrow_prev)}) 대비 약 {abs(lt_pct):.1f}% 증가하였으며, ")
            if proj:
                s += f"이는 {proj} 대형 프로젝트 관련 중장기 사업비 조달 또는 만기 도래 차입금의 차환 영향으로 해석됩니다"
            else:
                s += "이는 중장기 사업비 조달 또는 만기 도래 차입금의 차환 영향으로 해석됩니다"
            bs_sentences.append(s + ".")
        # 케이스 5: 차입금 감소 → 부담 완화
        elif (st_pct is not None and st_pct < -15) or (lt_pct is not None and lt_pct < -15):
            decreases = []
            if st_pct is not None and st_pct < -15:
                decreases.append(f"단기차입금이 약 {abs(st_pct):.1f}% 감소")
            if lt_pct is not None and lt_pct < -15:
                decreases.append(f"장기차입금이 약 {abs(lt_pct):.1f}% 감소")
            bs_sentences.append("차입 측면에서는 " + ", ".join(decreases) +
                                "하며 전반적인 차입 부담이 완화된 모습입니다.")

    # ── F. 자본총계 ──
    if equity_cur is not None:
        if equity_prev is not None and equity_prev != 0:
            eq_pct = (equity_cur - equity_prev) / abs(equity_prev) * 100
            if abs(eq_pct) >= 3:
                direction = "감소" if eq_pct < 0 else "증가"
                bs_sentences.append(
                    f"자본총계는 {_fmt_억(equity_cur)}으로 전기 말({_fmt_억(equity_prev)}) 대비 "
                    f"약 {abs(eq_pct):.1f}% {direction}하였습니다."
                )
            else:
                bs_sentences.append(f"자본총계는 {_fmt_억(equity_cur)}을 유지하고 있습니다.")
        else:
            bs_sentences.append(f"자본총계는 {_fmt_억(equity_cur)}입니다.")

    # ── G-0. 수주 변화 보충 (앞 항목에서 프로젝트 언급이 없었을 경우 보충) ──
    _mentioned_projects_in_bs = (
        (ar_pct is not None and abs(ar_pct) >= 5) or
        (unbilled_pct is not None and abs(unbilled_pct) >= 10) or
        bool(borrow_changes)
    )
    if order_changes and not _mentioned_projects_in_bs:
        # 앞 항목 어디에서도 프로젝트가 언급되지 않은 경우 → 독립 수주 변화 서술
        oc_parts = []
        new_projs = order_changes.get("new_projects", [])
        increased = order_changes.get("increased", [])
        decreased = order_changes.get("decreased", [])
        top_by_bal = order_changes.get("top_by_balance", [])

        if new_projs:
            names = ", ".join(p["name"] for p in new_projs[:3])
            oc_parts.append(f"금기 중 {names} 등 신규 대형 프로젝트가 수주잔고에 새로 편입되었으며")
        if increased:
            names = ", ".join(p["name"] for p in increased[:2])
            oc_parts.append(f"{names} 등은 공정 초·중반 진행에 따라 계약잔액이 확대되었습니다")
        if decreased:
            names = ", ".join(p["name"] for p in decreased[:2])
            oc_parts.append(f"{names} 등은 공정 후반 진입에 따라 계약잔액이 축소되는 모습입니다")

        if oc_parts:
            bs_sentences.append(
                "한편 수주 현황 측면에서는 " + ", ".join(oc_parts) + "."
            )
        elif top_by_bal:
            names = ", ".join(p["name"] for p in top_by_bal[:3])
            bs_sentences.append(
                f"한편 수주잔고 기준 주요 진행 프로젝트로는 {names} 등이 있으며, "
                f"이들 현장의 공정 진행에 따른 운전자본 변동이 자산·부채 구조에 반영되고 있습니다."
            )

    # ── G. 종합 평가 ──
    summary_parts = []
    # 운전자본 부담 (매출채권 또는 미청구공사 증가)
    if (ar_pct is not None and ar_pct > 5) or (unbilled_pct is not None and unbilled_pct > 5):
        summary_parts.append("매출채권·미청구공사 등 운전자본성 자산 부담이 확대된 모습")
    # 자산부채 정상화 (선수금/초과청구공사 감소)
    if (advance_cur is not None and advance_prev is not None and advance_prev != 0
            and (advance_cur - advance_prev) / abs(advance_prev) < -0.05):
        summary_parts.append("선수금 및 초과청구공사 축소 등 자산·부채 구조의 정상화 진행")
    # 차입 부담 확대
    if (st_pct is not None and st_pct > 15) or (lt_pct is not None and lt_pct > 15):
        summary_parts.append("외부자금 의존도 상승")
    # 차입 부담 완화
    elif (st_pct is not None and st_pct < -15):
        summary_parts.append("차입 부담 완화")

    if summary_parts:
        # 마지막 단어의 받침에 따라 조사 선택
        last_part = summary_parts[-1]
        last_char = last_part.rstrip()[-1] if last_part else ""
        josa = "을"
        if "가" <= last_char <= "힣":
            code = (ord(last_char) - ord("가")) % 28
            josa = "을" if code != 0 else "를"
        bs_sentences.append(
            "종합적으로 시공사의 재무구조는 " + ", ".join(summary_parts) + josa + " 보이고 있으며, "
            "보유 유동성과 신용도를 감안할 때 단기적인 자금 운용 부담은 관리 가능한 범위 내에서 "
            "지속적인 모니터링이 필요할 것으로 판단됩니다."
        )

    para2 += " ".join(bs_sentences)
    texts.append(para2)
    return texts


def _generate_section3_narrative_rulebased(company_name, ratio_data, ratio_periods):
    """시트3 서술문: 안정성/성장성/수익성 분석 (규칙 기반 폴백)"""
    texts = []
    cur_p = ratio_periods[0] if ratio_periods else None
    prev_p = ratio_periods[1] if len(ratio_periods) > 1 else None
    cur_label = period_label(*cur_p) if cur_p else ""
    prev_label = period_label(*prev_p) if prev_p else ""

    def rv(keyword):
        return _get(ratio_data, keyword, cur_p)

    def rv_prev(keyword):
        return _get(ratio_data, keyword, prev_p) if prev_p else None

    # ── 1) 안정성비율 ──
    cr = rv("유동비율")
    cr_p = rv_prev("유동비율")
    dr = rv("부채비율")
    dr_p = rv_prev("부채비율")
    bd = rv("차입금의존도")
    bd_p = rv_prev("차입금의존도")
    ic = rv("이자보상배율")
    ic_p = rv_prev("이자보상배율")
    er = rv("자기자본비율")
    er_p = rv_prev("자기자본비율")

    t1 = f"1) 안정성비율\n\n"
    if cr is not None:
        t1 += f"{cur_label} 시공사의 연결기준 유동비율은 {cr:.1f}%로"
        if cr_p is not None:
            t1 += f", {prev_label}({cr_p:.1f}%) 대비 {_updown(cr, cr_p)}하였습니다. "
        else:
            t1 += " 입니다. "
    if dr is not None:
        t1 += f"부채비율은 {dr:.1f}%"
        if dr_p is not None:
            t1 += f"로 {prev_label}({dr_p:.1f}%) 대비 {_updown(dr, dr_p)}하였고, "
        else:
            t1 += "이며, "
    if bd is not None:
        t1 += f"차입금의존도는 {bd:.1f}%"
        if bd_p is not None:
            t1 += f"로 {prev_label}({bd_p:.1f}%) 대비 {_updown(bd, bd_p)}하였습니다. "
        else:
            t1 += "입니다. "
    if ic is not None:
        t1 += f"이자보상배율은 {ic:.1f}배"
        if ic_p is not None:
            t1 += f"로 {prev_label}({ic_p:.1f}배) 대비 {_updown(ic, ic_p)}하여 이자지급능력은 {'양호' if ic >= 3 else '주의가 필요한'} 수준입니다. "
        else:
            t1 += f"로 {'양호한' if ic >= 3 else '주의가 필요한'} 수준입니다. "
    if er is not None:
        t1 += f"자기자본비율은 {er:.1f}%입니다."
    texts.append(t1)

    # ── 2) 성장성비율 ──
    sg = rv("매출액증가율")
    og = rv("영업이익증가율")

    t2 = f"2) 성장성비율\n\n"
    if sg is not None:
        direction = "증가" if sg > 0 else "감소"
        t2 += f"시공사의 {cur_label} 연결기준 매출액은 전년 동기 대비 {abs(sg):.1f}% {direction}하였습니다. "
    if og is not None:
        direction = "증가" if og > 0 else "감소"
        t2 += f"영업이익은 전년 동기 대비 {abs(og):.1f}% {direction}하였습니다. "
        if og > 20:
            t2 += "영업이익의 높은 증가율은 원가 구조 개선 및 매출 확대에 기인한 것으로 판단됩니다."
        elif og < -20:
            t2 += "영업이익의 감소는 원가 상승 및 시장 환경 변화 영향으로 판단되며, 지속적인 모니터링이 필요합니다."
    texts.append(t2)

    # ── 3) 수익성비율 ──
    gm = rv("매출총이익률")
    gm_p = rv_prev("매출총이익률")
    om = rv("영업이익률")
    om_p = rv_prev("영업이익률")
    em = rv("EBITDA마진율")
    em_p = rv_prev("EBITDA마진율")

    t3 = f"3) 수익성비율\n\n"
    if gm is not None and om is not None and em is not None:
        t3 += f"시공사의 {cur_label} 매출총이익률 {gm:.1f}%, 영업이익률 {om:.1f}%, EBITDA마진율 {em:.1f}%를 기록하였습니다. "
        if gm_p is not None and om_p is not None and em_p is not None:
            t3 += f"{prev_label}(각각 {gm_p:.1f}%, {om_p:.1f}%, {em_p:.1f}%) 대비 "
            improved = sum(1 for c, p in [(gm, gm_p), (om, om_p), (em, em_p)] if c > p)
            if improved >= 2:
                t3 += "수익성이 전반적으로 개선된 모습입니다. "
            elif improved == 0:
                t3 += "수익성이 전반적으로 저하된 모습이며, 원가 관리 및 수익 구조 개선이 필요할 것으로 판단됩니다. "
            else:
                t3 += "수익성이 혼조세를 보이고 있습니다. "
    texts.append(t3)
    return texts


# ──────────────────────────────────────────────
# 섹션3 하이브리드 서술문 (규칙 팩트 추출 + Claude LLM)
# ──────────────────────────────────────────────
LLM_MODEL = "claude-sonnet-4-6"
LLM_CACHE_DIR = os.path.join(SCRIPT_DIR, ".cache", "narratives")
NEWS_CACHE_DIR = os.path.join(SCRIPT_DIR, ".cache", "news")
LLM_TIMEOUT_SEC = 300  # CLI + 웹검색 여유 (여러 회사 일괄 검색 대비)
LLM_MAX_RETRIES = 1
PROMPT_VERSION = "v5"  # v5: 원재료 단가 변동 컨텍스트 추가 (철근·후판·레미콘·시멘트 전기대비 변동률)
WEB_SEARCH_ENABLED = True
WEB_SEARCH_MAX_USES = 3
# LLM 백엔드: "cli"(기본, Claude Max 구독), "api"(강제 API). auto는 더 이상 권장하지 않음.
LLM_BACKEND = os.environ.get("LLM_BACKEND", "cli").lower()

# Few-shot: 실제 샘플 보고서에서 추출한 2개 사례
FEWSHOT_EXAMPLES = [
    {
        "회사": "㈜대우건설",
        "기준시점": "2025년 3분기",
        "전기": "2024년",
        "컨텍스트": {
            "안정성": {
                "유동비율": {"cur": 226.3, "prev": 159.4},
                "부채비율": {"cur": 228.7, "prev": 176.8},
                "차입금의존도": {"cur": 34.3, "prev": 22.7},
            },
            "성장성": {
                "매출액증가율": -19.3,
                "영업이익증가율": 2.9,
            },
            "수익성": {
                "매출총이익률": {"cur": 10.6, "prev": 8.8},
                "영업이익률": {"cur": 4.6, "prev": 3.8},
                "EBITDA마진율": {"cur": 5.9, "prev": 5.0},
            },
            "원인단서": {
                "장기차입금_방향": "급증 (사채 발행 차환)",
                "주택_원가율": "약 11.4% 유지",
                "수주잔고_변화": "48.8조원 (전년말 대비 +9.8%)",
            },
        },
        "출력": {
            "안정성": "2025년 3분기말 유동비율은 226.3%로 2024년말(159.4%) 대비 개선되어 단기 유동성은 양호한 수준입니다. 다만, 부채비율은 228.7%(전년말 176.8%)로 상승, 차입금의존도도 34.3%(전년말 22.7%)로 확대되며 레버리지 부담은 증가했습니다. 특히 차입 구조 측면에서 장기차입금 및 사채가 큰 폭 증가하며 부채 확대를 주도한 반면, 단기차입금은 감소해 '단기 축소·장기 확대' 형태로 차입 구조가 장기화된 모습입니다. 이는 무보증사채 발행의 조달자금이 채무상환자금으로 공시되는 등 차환(만기 대응) 수요가 장기성 조달로 반영된 결과로 판단됩니다.",
            "성장성": "시공사는 2025년 3분기 누적 연결기준 매출액이 전년 동기 대비 19.3% 감소하였습니다. 매출 감소는 진행 현장 수 감소에 따른 국내 주택건축 부문의 매출 축소 영향이 가장 큰 것으로 나타납니다. 반면 영업이익은 전년 동기 대비 2.9% 증가하여, 외형은 줄었으나 수익성은 방어된 흐름으로 해석됩니다. 수주잔고는 48.8조원으로 전년말 대비 9.8% 확대되어 중장기 매출 기반은 오히려 강화된 모습이며, 단기적으로는 주택 매출 둔화로 외형 감소 압력이 존재하나, 수주 회복세를 감안하면 중장기 매출 정상화 여력은 유효한 것으로 판단됩니다.",
            "수익성": "시공사는 2022년 이후 원자재·인건비 상승 영향으로 국내 사업 원가 부담이 확대되며 수익성이 저하된 바 있으나, 2025년 3분기 누적 기준 수익성 지표는 개선 흐름을 보였습니다. 매출총이익률은 10.6%(전년 8.8%), 영업이익률은 4.6%(전년 3.8%), EBITDA 마진율은 5.9%(전년 5.0%)로 상승하며 원가율 개선 효과가 확인되었으며, 이는 회사가 현장 원가율 개선 및 선별 수주 기반의 내실경영을 지속한 가운데 주택건축 부문에서 매출총이익률이 11%대를 유지하며 전체 수익성을 방어한 점이 핵심으로 판단됩니다. 다만, 준공 단지의 미분양 해소 및 관련 충당금 반영 여부에 따라 향후 수익성 변동성이 확대될 가능성이 있어 지속적인 점검이 필요할 것으로 판단됩니다.",
        },
    },
    {
        "회사": "현대건설㈜",
        "기준시점": "2025년 3분기",
        "전기": "2024년",
        "컨텍스트": {
            "안정성": {
                "유동비율": {"cur": 152.4, "prev": 143.9},
                "부채비율": {"cur": 170.9, "prev": 179.3},
                "차입금의존도": {"cur": 11.7, "prev": 8.4},
                "이자보상배율": {"cur": 5.9, "prev": None},
            },
            "성장성": {
                "매출액증가율": -9.5,
                "영업이익증가율": None,
            },
            "수익성": {
                "매출총이익률": {"cur": 6.0, "prev": -0.7},
                "영업이익률": {"cur": 2.3, "prev": -3.9},
                "EBITDA마진율": {"cur": 3.0, "prev": -3.2},
            },
            "원인단서": {
                "해외사업_전년": "대규모 예정원가 조정 및 공사손실 인식",
                "매출채권_방향": "증가 (운전자본 부담 확대)",
                "단기차입금_방향": "증가",
            },
        },
        "출력": {
            "안정성": "2025년 3분기 말 기준 시공사의 유동비율은 152.4%로 전년 말 143.9% 대비 개선되어 형식적인 단기 유동성 지표는 완화된 모습입니다. 다만 매출채권 및 미청구공사 증가로 운전자본 부담이 확대된 상황을 감안할 때, 유동비율 개선이 실질적인 현금 유동성 회복으로까지 이어졌다고 보기는 제한적입니다. 부채비율은 170.9%로 전년 말 179.3% 대비 하락하며 레버리지 수준은 다소 완화되었으나, 차입금의존도는 11.7%로 전년 말 8.4% 대비 상승하여 운전자본 증가에 대응한 차입 확대가 재무구조에 반영된 모습입니다. 이자보상배율은 5.9배로 전년의 음(-)의 수준에서 벗어나 개선되었으나, 수익성 회복 초기 단계에서 이자부담에 대한 완충력은 제한적인 수준에 머물러 있어 단기적인 재무 안정성에 대해서는 보수적인 관리가 요구되는 상황으로 판단됩니다.",
            "성장성": "2025년 3분기 기준 시공사의 매출액증가율은 -9.5%로 전년 대비 감소 전환되었으며, 이는 주택 및 건축 부문을 중심으로 신규 착공 및 분양 물량 축소가 지속된 영향이 반영된 결과로 해석됩니다. 이러한 매출 성장 둔화는 건설업 특성상 과거 착공 물량 감소가 시차를 두고 매출로 반영되는 구조적 요인과 더불어, 분양시장 위축에 따른 주택사업 매출 감소 영향이 복합적으로 작용한 결과로 판단됩니다. 다만 전년에는 대규모 손실 인식에 따른 기저효과로 성장성 지표의 변동성이 확대되었던 점을 감안할 때, 2025년에는 외형 측면에서 조정 국면이 이어지고 있는 것으로 평가됩니다.",
            "수익성": "2025년 3분기 기준 시공사의 수익성 지표는 전년 대비 뚜렷한 개선 흐름을 보이고 있습니다. 매출총이익률은 6.0%로 2024년 -0.7%에서 흑자전환되었으며, 이는 2024년에 해외사업을 중심으로 반영되었던 대규모 예정원가 조정과 공사손실 인식 영향이 상당 부분 해소된 데 따른 결과로 해석됩니다. 영업이익률 역시 2.3%로 전년 -3.9% 대비 회복되었는데, 이는 고원가 프로젝트의 손실 인식이 선반영된 이후 공정이 정상화되면서 추가적인 손실 부담이 완화된 영향이 반영된 것으로 판단됩니다. EBITDA마진율은 3.0%로 전년 -3.2%에서 유의미하게 개선되어 수익성 회복은 점진적인 과정에 있는 것으로 평가되나, 구조적인 이익 창출력 회복 여부는 향후 주택사업 매출 정상화와 해외 프로젝트 원가 관리 성과에 따라 좌우될 것으로 보입니다.",
        },
    },
]


def _load_api_key():
    """API 키 로딩: 환경변수 → .env 파일 → None"""
    key = os.environ.get("ANTHROPIC_API_KEY")
    if key:
        return key.strip()
    env_path = os.path.join(SCRIPT_DIR, ".env")
    if os.path.exists(env_path):
        try:
            with open(env_path, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line or line.startswith("#") or "=" not in line:
                        continue
                    k, v = line.split("=", 1)
                    if k.strip() == "ANTHROPIC_API_KEY":
                        return v.strip().strip('"').strip("'")
        except Exception:
            pass
    return None


def _find_claude_cli():
    """claude CLI 실행파일 경로 탐색 (Windows .cmd 래퍼 포함).
    모듈 레벨에서 한 번만 탐색해 캐시."""
    import shutil
    for name in ("claude", "claude.cmd", "claude.exe"):
        p = shutil.which(name)
        if p:
            return p
    return None


_CLAUDE_CLI_PATH_CACHE = None


def _get_claude_cli_path():
    global _CLAUDE_CLI_PATH_CACHE
    if _CLAUDE_CLI_PATH_CACHE is None:
        _CLAUDE_CLI_PATH_CACHE = _find_claude_cli() or ""
    return _CLAUDE_CLI_PATH_CACHE or None


def _llm_call_claude_cli(system_prompt, user_prompt, use_web_search=False, timeout_sec=None):
    """Claude Code CLI(`claude -p`)를 subprocess로 호출. MAX 구독 쿼터 사용.
    system_prompt는 임시 파일로, user_prompt는 stdin으로 전달 → Windows 인자 길이 제한 우회.
    return: (text, news_meta, error_str)."""
    import subprocess
    import json as _json
    import tempfile
    timeout_sec = timeout_sec or LLM_TIMEOUT_SEC

    claude_path = _get_claude_cli_path()
    if not claude_path:
        return None, None, "claude CLI 미설치 (PATH 확인)"

    # JSON 강제 + 설명 금지 규칙을 시스템 프롬프트 앞에 덧붙임
    reinforced_system = (
        "당신은 JSON API입니다. 응답은 오직 유효한 JSON 객체 하나만 출력하세요. "
        "설명, 마크다운 헤더(#), 코드블록(```), 이모지, 인용 링크, 출처 목록 모두 금지. "
        "{ 로 시작하고 } 로 끝나는 JSON 문자열만 출력하세요.\n\n"
        + system_prompt
    )

    # 시스템 프롬프트를 임시 파일에 저장 (UTF-8)
    sys_prompt_fd, sys_prompt_path = tempfile.mkstemp(prefix="claude_sys_", suffix=".txt")
    try:
        with os.fdopen(sys_prompt_fd, "w", encoding="utf-8") as f:
            f.write(reinforced_system)

        cmd = [
            claude_path, "-p",
            "--model", LLM_MODEL,
            "--output-format", "json",
            "--no-session-persistence",
            "--system-prompt-file", sys_prompt_path,
            # DART 원문(비신뢰 텍스트)이 프롬프트에 포함되므로 방어적으로
            # 파일시스템/셸 도구는 항상 차단 (prompt injection 방어)
            "--disallowedTools", "Bash,Edit,Write,NotebookEdit",
        ]
        if use_web_search:
            cmd.extend(["--allowedTools", "WebSearch,WebFetch"])

        # 출력 토큰 한도 확장 (default 32k → 64k). 시트7 v3 4종 지급보증 표 + PF 세부에 필요.
        cli_env = os.environ.copy()
        cli_env.setdefault("CLAUDE_CODE_MAX_OUTPUT_TOKENS", "64000")

        # user prompt는 stdin으로 전달
        try:
            proc = subprocess.run(
                cmd,
                input=user_prompt,
                capture_output=True, text=True, encoding="utf-8", errors="replace",
                timeout=timeout_sec,
                env=cli_env,
            )
        except subprocess.TimeoutExpired:
            return None, None, "CLI 타임아웃"
        except FileNotFoundError:
            return None, None, f"claude CLI 실행 실패 (경로: {claude_path})"
        except OSError as e:
            # Windows .cmd가 shell=False로 실패 시 shell=True 재시도
            if sys.platform == "win32":
                try:
                    proc = subprocess.run(
                        cmd,
                        input=user_prompt,
                        capture_output=True, text=True, encoding="utf-8", errors="replace",
                        timeout=timeout_sec,
                        shell=True,
                        env=cli_env,
                    )
                except Exception as e2:
                    return None, None, f"CLI 재시도 실패: {e2}"
            else:
                return None, None, f"CLI OSError: {e}"
        except Exception as e:
            return None, None, f"CLI 예외: {e}"
    finally:
        try:
            os.remove(sys_prompt_path)
        except Exception:
            pass

    if proc.returncode != 0:
        # stdout에 JSON 메타가 있을 수 있음 (Claude API 에러 등). stdout 우선 시도.
        if proc.stdout:
            try:
                meta_err = _json.loads(proc.stdout)
                err_msg = str(meta_err.get("result", ""))[:400]
                return None, None, f"CLI rc={proc.returncode} (API): {err_msg}"
            except Exception:
                pass
        return None, None, f"CLI rc={proc.returncode}: {(proc.stderr or '')[-300:]}"

    try:
        meta = _json.loads(proc.stdout)
    except Exception as e:
        stdout_snip = (proc.stdout or "")[:200]
        return None, None, f"CLI 메타 파싱 실패: {e} | stdout={stdout_snip!r}"

    if meta.get("is_error"):
        return None, None, f"CLI 에러: {str(meta.get('result',''))[:200]}"

    text = meta.get("result", "")
    if not isinstance(text, str) or not text.strip():
        return None, None, "CLI 빈 응답"

    # 웹검색 횟수 추출 (URL은 stream-json 아니므로 획득 불가)
    usage = meta.get("usage", {}) or {}
    stu = usage.get("server_tool_use", {}) or {}
    ws_count = stu.get("web_search_requests", 0)
    wf_count = stu.get("web_fetch_requests", 0)
    news_meta = []
    if ws_count:
        news_meta.append({"type": "meta", "backend": "cli", "web_search_requests": ws_count})
    if wf_count:
        news_meta.append({"type": "meta", "backend": "cli", "web_fetch_requests": wf_count})
    return text, news_meta, None


def _llm_call_api(system_prompt, user_prompt, use_web_search=False, max_tokens=4000):
    """기존 Anthropic API 경로. 실패 시 (None, None, err)."""
    api_key = _load_api_key()
    if not api_key:
        return None, None, "API 키 없음"
    try:
        import anthropic
    except ImportError:
        return None, None, "anthropic SDK 미설치"

    client = anthropic.Anthropic(api_key=api_key, timeout=float(LLM_TIMEOUT_SEC))
    kwargs = dict(
        model=LLM_MODEL,
        max_tokens=max_tokens,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
    )
    if use_web_search:
        kwargs["tools"] = [{
            "type": "web_search_20250305",
            "name": "web_search",
            "max_uses": WEB_SEARCH_MAX_USES,
        }]
    try:
        resp = client.messages.create(**kwargs)
    except Exception as e:
        return None, None, f"API 호출 실패: {e}"
    text, news = _extract_text_and_news(resp)
    return text, news, None


def _llm_invoke(system_prompt, user_prompt, use_web_search=False, max_tokens=4000,
                  timeout_sec=None):
    """백엔드 추상화: LLM_BACKEND에 따라 CLI/API 선택. 기본은 CLI 단독 (Claude Max 구독).
    return: (text, news_meta) — 실패 시 (None, None)."""
    attempts = []
    if LLM_BACKEND == "api":
        attempts = [("api", _llm_call_api)]
    elif LLM_BACKEND == "auto":
        # 명시적으로 auto 지정한 경우만 폴백 시도
        attempts = [("cli", _llm_call_claude_cli), ("api", _llm_call_api)]
    else:  # "cli" (기본)
        attempts = [("cli", _llm_call_claude_cli)]

    for backend_name, func in attempts:
        if backend_name == "api":
            text, news, err = func(system_prompt, user_prompt, use_web_search=use_web_search, max_tokens=max_tokens)
        else:
            text, news, err = func(system_prompt, user_prompt, use_web_search=use_web_search,
                                     timeout_sec=timeout_sec)
        if text:
            print(f"  [LLM] 백엔드: {backend_name} 성공")
            return text, news
        print(f"  [LLM] 백엔드: {backend_name} 실패 - {err}")
    return None, None


def _ratio_change(cur, prev):
    if cur is None or prev is None:
        return None
    return round(cur - prev, 2)


# ──────────────────────────────────────────────
# 차입금 및 사채 — LLM hybrid 파서
# ──────────────────────────────────────────────
BORROWINGS_CACHE_DIR = os.path.join(SCRIPT_DIR, ".cache", "borrowings")
# BORROWINGS_PROMPT_VERSION 은 시스템 프롬프트와 함께 정의 (캐시키)


def _borrowings_cache_path(rcept_no):
    safe = re.sub(r'[\\/*?:"<>|]', "_", str(rcept_no))
    return os.path.join(BORROWINGS_CACHE_DIR,
                        f"{safe}_{BORROWINGS_PROMPT_VERSION}.json")


def _build_borrowings_user_prompt(raw_sections):
    """raw sections를 LLM에 보낼 user prompt로 변환.
    표 보존 마크다운(`| cell@col | cell[col1-col2] |`) 형식 안내 헤더 포함.
    """
    header = (
        "[입력 형식 안내]\n"
        "각 섹션은 사업보고서 본문에서 추출한 차입금/사채 관련 영역. 일부는 XBRL 표 형식 보존 마크다운.\n"
        "마크다운 표 행은 `| cell@col | cell[col1-col2] | ... |` 형태로 셀 위치 정보 포함:\n"
        "  - `text@N` = N번 컬럼에 위치한 셀\n"
        "  - `text[colA-colB]` = A번~B번 컬럼에 걸친 셀 (COLSPAN)\n"
        "  - `value~Member` = XBRL ACODE 메타데이터 (lender 식별 단서, 예: ~AlbatrossKFirstCoLtd = 알바트로스케이제일차)\n"
        "동일 컬럼 위치를 공유하는 셀들은 같은 row 데이터로 매핑. 예시:\n"
        "  헤더 행: `| 일반대출[col3-62] | 운영자금대출[col63-122] |`\n"
        "  거래상대방 행: `| ㈜알바트로스[col3-5] | 산업은행[col9-11] | ... |`\n"
        "  단기차입금 행: `| 100,000@5 | 0@8 | 10,000@11 | ... |`\n"
        "  → col5 ∈ col3-5(알바트로스 범위) ∈ col3-62(일반대출 범위) → 일반대출/알바트로스/100,000 매핑\n\n"
    )
    blocks = []
    for i, sec in enumerate(raw_sections):
        title = sec.get("title", f"섹션 {i+1}")
        body = "\n".join(sec.get("lines", []))
        # 표 보존으로 raw가 늘어나므로 cap 확대 (12000 → 30000 → 50000).
        # 동부건설 2025_4Q 사례: raw 34,774자에서 28,275자에 "장기차입금" 키워드 → 30k cap에 사채/추가 lender 잘림
        if len(body) > 50000:
            body = body[:50000] + "\n... [truncated]"
        blocks.append(f"=== 섹션 {i+1}: {title} ===\n{body}")
    return header + "\n\n".join(blocks)


BORROWINGS_PROMPT_VERSION = "v2"

BORROWINGS_SYSTEM_PROMPT = """당신은 한국 건설사 DART 사업보고서의 차입금·사채 주석을 정확히 구조화하는 파서입니다.

입력: DART 보고서 본문 raw text. 일부는 XBRL 표 보존 마크다운 형식(셀 위치 정보 포함)이고 일부는 평면 텍스트입니다.
출력: 아래 스키마의 JSON 한 객체. 마크다운/설명/이모지/주석 금지. `{` 로 시작하고 `}` 로 끝남.

## 스키마

```
{
  "scope": "연결" | "별도",
  "as_of_period": "당분기말" | "당기말" | "당반기말" 등 보고서 기준 시점 라벨,
  "unit": "백만원" | "천원" | "억원",
  "report_style": "detailed" | "summary",  // detailed=상세형(현대건설/현대엔지니어링: 항목별 차입처/이자율), summary=요약형(대우건설/DL건설: 금융상품부채 묶음표)
  "short_term_borrowings": {
    "items": [
      {
        "name": "구분 (예: 무역금융, 신용대출, 시설자금대출)",
        "lender": "차입처 (예: 국민은행, 농협은행 외)",
        "rate": "이자율 — 단일은 '3.83', 범위는 '4.62~5.68', 미공시는 '-'",
        "amount": 정수 (백만원 기준),
        "footnote_refs": ["*", "*1"]  // (*) 또는 (주1) 등 주석 참조
      }
    ],
    "subtotal": 정수 또는 null,  // 차감 전 소계
    "deductions": [{"label": "현재가치할인차금", "amount": 음수 정수}],
    "total": 정수  // 최종 합계 (차감 후)
  },
  "long_term_borrowings": {
    "items": [...],  // 동일 구조
    "subtotal": 정수,
    "deductions": [
      {"label": "현재가치할인차금", "amount": -2326},
      {"label": "1년이내만기도래분", "amount": -175292}
    ],
    "total": 정수
  },
  "bonds": {
    "items": [
      {
        "name": "사채 종류명 (예: 공모무보증 1, 제2회 무보증사채)",
        "issue_date": "YYYY-MM-DD" 또는 null,
        "maturity": "YYYY-MM-DD" 또는 null,
        "rate": "3.16",
        "amount": 정수,
        "footnote_refs": []
      }
    ],
    "subtotal": 정수,
    "deductions": [
      {"label": "사채할인발행차금", "amount": -3402},
      {"label": "1년이내만기도래분", "amount": -559751}
    ],
    "total": 정수
  },
  "summary_table": null | {  // report_style=summary 일 때만 채움. 단/장기 금융상품부채 묶음표
    "groups": [
      {
        "group": "단기 금융상품부채",
        "items": [{"label": "단기차입금 및 사채", "amount": 1278744}],
        "subtotal": 1321630
      },
      {
        "group": "장기 금융상품부채",
        "items": [...],
        "subtotal": 3221823
      }
    ],
    "total": 4543453
  },
  "maturity_breakdown": null | {  // 차입금 및 리스부채의 잔존계약 만기별 구분 표
    "columns": ["장부금액", "계약상 현금흐름", "1년 이하", "1~2년", "2~3년", "3년 초과"] 또는 회사별 변형,
    "rows": [
      {"label": "차입금", "values": [4439751, 4844715, 1469659, 1390892, 1453626, 530538]},
      {"label": "리스부채", "values": [...]}
    ]
  },
  "footnotes": [
    {"ref": "*", "text": "상기 차입금과 관련하여 연결회사의 자산이 담보로 제공되어 있습니다."},
    {"ref": "*1", "text": "..."}
  ]
}
```

## 핵심 규칙

1. **연결 우선**: 별도재무제표 주석 데이터는 무시하고 연결 기준만 사용. 입력에 (별도) 표기가 있으면 해당 섹션은 건너뛰기.
2. **당기만**: "당분기말" / "당기말" / "당반기말" 데이터만. "전기말" / "전기" / "전분기말" 데이터는 제외.
3. **단위 정규화**: 출력 amount는 모두 **백만원** 기준 정수. 입력 단위가 천원이면 1000으로 나누기, 억원이면 100을 곱하기, 결과는 반올림 정수.
4. **report_style 결정**:
   - 항목별 차입처·이자율·개별 금액이 풍부하게 있으면 `detailed` (현대건설형)
   - "단기차입금 및 사채" 같은 단일 라인으로만 묶여있으면 `summary` (대우건설형)
5. **차감 항목**: 음수로 표기. 흔한 라벨 = "현재가치할인차금", "사채할인발행차금", "1년이내만기도래분", "유동성장기부채", "유동성사채", "유동성 대체".
6. **차입처와 구분 분리**: 입력이 "무역금융 국민은행"처럼 한 줄에 합쳐져 있으면 `name`(=무역금융)과 `lender`(=국민은행)로 나눔.
7. **이자율 범위**: "하위범위/상위범위" 또는 "0.0462/0.0568" 쌍이 있으면 "4.62~5.68" 형태로 합치기. 단일이면 단일.
8. **회차 사채**: "공모 무보증 1", "공모 무보증 2" 같은 회차 표기는 그대로 name에 보존.
9. **데이터가 없는 섹션은 null**: items 비어있고 다른 형태에 데이터가 있다면 해당 객체 자체를 null로.
10. **추론 금지**: raw에 없는 항목은 만들지 말 것. 헷갈리면 null/빈 배열.

11. **[중요] 표 행 정렬 보존 — 컬럼 위치 기반 매핑**:
    XBRL 표 보존 마크다운(`| cell@col | cell[col1-col2] |`)을 보면, 데이터 행의 amount @col 위치가 lender 행/구분 행의 [colA-colB] 범위 안에 있는지 확인하여 동일 row로 매핑하세요.
    - 절대 lender 리스트 순서대로 시퀀셜 매칭하지 말 것 (단기차입금 amount 7개 + lender 20개일 때 처음 7개 lender만 가져가는 식의 추측 금지)
    - 단기차입금 데이터 행에서 amount가 표기된 col만 유효한 매핑. amount=0 이거나 `-`인 컬럼은 해당 lender의 단기차입금 0 (제외).
    - lender Member 힌트(`~AlbatrossKFirstCoLtd` 등)가 있으면 이를 우선 신뢰. ACODE에 명시된 lender = 정답.
    - 예: lender 행 `㈜알바트로스[col3-5] | 와이케이[col6-8] | 산업은행[col9-11]`, 단기 행 `100,000@5 | -@6 | -@7 | -@8`. col5 ∈ [col3-5] → 알바트로스에게 100,000 매핑. col6-8은 -@ 이므로 와이케이 0.

12. **단기차입금 이자율도 채울 것**:
    단기차입금 표에 이자율 컬럼(`범위`, `하위범위`, `상위범위`, 숫자, "변동" 등)이 표기되면 반드시 rate 필드를 채워야 함. raw에 명시 없을 때만 "-" 사용. 단기차입금 모든 items.rate가 "-"인 경우는 raw 재확인 필요 (대부분 누락 의심).

13. **검증 가능성**:
    short_term_borrowings.items[*].amount 합 ≈ subtotal (오차 ±1%) 이어야 함. long_term_borrowings도 동일. 차이 클 시 누락된 lender 의심하고 raw 재검토.
"""


def parse_borrowings_bonds_via_llm(raw_sections, rcept_no=None):
    """raw section들을 LLM에 보내 구조화된 JSON으로 변환.
    캐시: rcept_no 기반 영구 캐시 (보고서 immutable).
    실패 시 None 반환 → 호출자가 정규 파서로 fallback.
    """
    if not raw_sections:
        return None

    # 캐시 조회
    cache_path = None
    if rcept_no:
        cache_path = _borrowings_cache_path(rcept_no)
        if os.path.exists(cache_path):
            try:
                with open(cache_path, "r", encoding="utf-8") as f:
                    cached = json.load(f)
                print(f"  [차입금 LLM] 캐시 사용: {os.path.basename(cache_path)}")
                return cached
            except Exception:
                pass

    user_prompt = _build_borrowings_user_prompt(raw_sections)
    print(f"  [차입금 LLM] 호출 — raw {len(raw_sections)}개 섹션, prompt {len(user_prompt)}자")

    # 차입금 파싱은 CLI(MAX 구독) 전용으로 호출. API fallback 비활성화 (credit 절약).
    # 큰 raw(한화 13.9KB, 동부건설 30KB) 대비 CLI timeout 1200s.
    text, _news, _err = _llm_call_claude_cli(
        BORROWINGS_SYSTEM_PROMPT, user_prompt,
        use_web_search=False, timeout_sec=1200)
    if not text:
        print(f"  [차입금 LLM] 실패 — {_err or 'text None'}")
        return None

    # JSON 추출 + 파싱
    text = text.strip()
    # 마크다운 코드블록 제거
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    # JSON 블록 추출
    start = text.find("{")
    end = text.rfind("}")
    if start < 0 or end < 0 or end <= start:
        print("  [차입금 LLM] JSON 블록 없음")
        return None
    json_str = text[start:end + 1]
    try:
        result = json.loads(json_str)
    except json.JSONDecodeError as e:
        print(f"  [차입금 LLM] JSON 파싱 실패: {e}")
        return None

    # 검증: 실패(합계 ±1% 초과 불일치 또는 예외) 시 캐시 저장 생략 + 경고 플래그 부착
    try:
        valid, mismatch_msgs = _validate_borrowings_output(result)
    except Exception as e:
        valid, mismatch_msgs = False, [f"검증 중 예외: {e}"]

    if not valid:
        warning = "; ".join(mismatch_msgs) or "차입금 LLM 출력 자동 검증 실패"
        result["_validation_warning"] = warning
        print(f"  [차입금 LLM] 검증 실패({warning}) — 캐시 저장 생략, 시트6에 경고 표기")
    elif cache_path:
        # 캐시 저장 (검증 통과 시에만)
        os.makedirs(os.path.dirname(cache_path), exist_ok=True)
        try:
            with open(cache_path, "w", encoding="utf-8") as f:
                json.dump(result, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    return result


def _coerce_amount_int(v):
    """LLM amount 필드를 int로 강제 변환. "1,234" 같은 문자열 허용. 실패 시 0."""
    if isinstance(v, bool):
        return 0
    if isinstance(v, (int, float)):
        return int(v)
    if isinstance(v, str):
        s = v.replace(",", "").replace(" ", "").strip()
        if not s or s in ("-", "n/a", "N/A"):
            return 0
        try:
            return int(float(s))
        except ValueError:
            return 0
    return 0


def _validate_borrowings_output(parsed):
    """LLM 차입금 출력 자동 검증.
    반환: (valid, mismatch_msgs)
    - valid=False: items.amount 합 vs subtotal 불일치(±1% 초과) → 캐시 저장 금지 대상
    - 그 외(lender/rate/사채일자 누락)는 경고 로그만 (valid에 영향 없음)
    """
    if not parsed:
        return True, []
    mismatches = []
    style = parsed.get("report_style") or ""
    for kind in ("short_term_borrowings", "long_term_borrowings"):
        block = parsed.get(kind) or {}
        if not isinstance(block, dict):
            continue
        items = block.get("items") or []
        if not items:
            continue
        subtotal = block.get("subtotal")
        sum_items = sum(_coerce_amount_int(it.get("amount")) for it in items if isinstance(it, dict))
        sub_int = _coerce_amount_int(subtotal)
        if sub_int and abs(sum_items - sub_int) > max(abs(sub_int) * 0.01, 1):
            msg = f"{kind} items 합({sum_items:,}) vs subtotal({sub_int:,}) 불일치"
            print(f"  [차입금 검증] ⚠ {msg}")
            mismatches.append(msg)
        # detailed인데 lender 모두 비어있음 (경고만)
        if style == "detailed":
            empty_lenders = sum(1 for it in items
                                if isinstance(it, dict) and not (it.get("lender") or "").strip())
            if empty_lenders >= len(items) * 0.5 and len(items) >= 3:
                print(f"  [차입금 검증] ⚠ {kind} lender 누락 비율 높음 ({empty_lenders}/{len(items)})")
            empty_rates = sum(1 for it in items
                              if isinstance(it, dict)
                              and str(it.get("rate") or "-").strip() in ("-", "", "n/a", "N/A"))
            if empty_rates == len(items) and len(items) >= 3:
                print(f"  [차입금 검증] ⚠ {kind} 모든 items.rate='-' (raw에 이자율 정보 누락 또는 추출 실패 의심)")
    # 사채 검증 (경고만)
    bonds = parsed.get("bonds") or {}
    bond_items = bonds.get("items") if isinstance(bonds, dict) else []
    bond_items = bond_items or []
    if bond_items:
        empty_dates = sum(1 for it in bond_items
                          if isinstance(it, dict) and not it.get("issue_date") and not it.get("maturity"))
        if empty_dates >= len(bond_items) * 0.5 and len(bond_items) >= 3:
            print(f"  [차입금 검증] ⚠ bonds 발행일·만기일 누락 비율 높음 ({empty_dates}/{len(bond_items)})")
    return (not mismatches), mismatches


# ──────────────────────────────────────────────
# 시트7 PF 우발부채 — LLM hybrid 파서
# ──────────────────────────────────────────────
CONTINGENCIES_CACHE_DIR = os.path.join(SCRIPT_DIR, ".cache", "contingencies")
CONTINGENCIES_PROMPT_VERSION = "v4"  # v4: 특수관계자 표(담보/지급보증) 추출 강화


def _contingencies_cache_path(rcept_no):
    safe = re.sub(r'[\\/*?:"<>|]', "_", str(rcept_no))
    return os.path.join(CONTINGENCIES_CACHE_DIR,
                        f"{safe}_{CONTINGENCIES_PROMPT_VERSION}.json")


CONTINGENCIES_SYSTEM_PROMPT = """당신은 한국 건설사 DART 사업보고서의 'PF 우발부채' 주석을 정확히 구조화하는 파서입니다.

입력: '2. 우발부채 등에 관한 사항' 섹션의 '다. 채무보증' + '라. 그 밖의 우발채무' raw text (XBRL 셀이 평면 텍스트로 떨어진 노이지한 형태)
출력: 아래 스키마의 JSON 한 객체. 마크다운/설명/이모지/주석 금지. `{` 로 시작하고 `}` 로 끝남.

## 스키마

```
{
  "scope": "연결" | "별도",
  "as_of_period": "2025년 9월말" | "2024년말" 등 보고서 기준 시점 라벨,
  "unit": "백만원" | "천원" | "억원",
  "intro_text": "본 회사는 PF와 관련하여 ..." 형태의 첫 단락 요약 (있으면),

  "summary_status": null | {
    "title": "우발채무 현황",
    "rows": [
      {"label": "정비사업(25건)(A)", "amount": 11098385, "is_subtotal": false},
      {"label": "본PF", "amount": 11098385, "is_subtotal": false},
      {"label": "기타사업(37건)(B) = (a)+(b)", "amount": 6430192, "is_subtotal": false},
      {"label": "브릿지론(a)", "amount": 2475147, "is_subtotal": false},
      {"label": "본PF(b)", "amount": 3955045, "is_subtotal": false},
      {"label": "PF관련 연대보증, 자금보충 합계(A+B)", "amount": 17528577, "is_subtotal": true},
      {"label": "책임준공 미이행시 조건부 채무인수", "amount": 32023089, "is_subtotal": false},
      {"label": "SOC 보증내역", "amount": 897592, "is_subtotal": false},
      {"label": "수분양자 중도금대출 보증", "amount": 2277916, "is_subtotal": false},
      {"label": "총 계", "amount": 52727174, "is_subtotal": true}
    ],
    "footnote": "(주1) PF 관련 ..."
  },

  "pf_details_redev": null | {
    "title": "부동산 PF 세부내역 - 정비사업",
    "columns": ["사업지역", "사업장구분", "PF종류", "신용보강종류", "채무자", "대출기간", "보증한도", "보증금액", "대출잔액"],
    "rows": [
      ["서울특별시", "공동주택", "본PF", "연대보증", "한남3재정비촉진구역주택재개발정비사업조합", "23.11~28.11", 2988000, 1574010, 1311675],
      ...
    ],
    "total_row": ["총 계", "총 계", "총 계", "총 계", "총 계", "총 계", 11098385, 6957658, 5799140],
    "footnote": "..."
  },

  "pf_details_other": null | {
    "title": "부동산 PF 세부내역 - 기타사업",
    "columns": [...],
    "rows": [...],
    "total_row": [...],
    "footnote": "..."
  },

  "pf_summary_table": null | {
    "title": "PF우발부채 요약표",
    "columns": ["구분", "종류", "보증한도", "보증금액", "대출잔액"],
    "rows": [
      ["단독 정비사업", "본PF", 10983452, 6917557, 5765723],
      ["단독 기타사업", "브릿지론", 2455147, 2455147, 2436967],
      ["단독 기타사업", "본PF", 3955045, 3914725, 3684885],
      ["컨소시엄 정비사업", "본PF", 114933, 40101, 33417],
      ["컨소시엄 기타사업", "브릿지론", 20000, 6380, 6380]
    ],
    "total_row": ["총 계", "총 계", 17528577, 13333910, 11927372]
  },

  "responsibility_completion": null | {
    "title": "부동산 PF 책임준공 약정내역",
    "columns": ["구분", "공사건수", "도급금액", "대출한도", "대출잔액"],
    "rows": [
      ["정비사업", 29, 9042910, 5103973, 2769067],
      ["기타사업", 43, 11656174, 9429534, 7639952]
    ],
    "total_row": ["합계", 72, 20699084, 14533507, 10409019]
  },

  "guarantees_provided": null | {  // 시공사가 타인(특수관계자 제외)에게 제공한 지급보증
    "title": "제공한 지급보증 내역",
    "columns": ["피보증처", "보증종류", "보증처", "특수관계자 여부", "보증한도", "보증금액"],
    "rows": [
      ["한국토지신탁(주) 외", "분양보증", "주택도시보증공사", "X", 500000, 250000]
    ],
    "total_row": null,
    "footnote": "..."
  },

  "guarantees_received": null | {  // 시공사가 보증기관/거래처로부터 제공받은 지급보증
    "title": "제공받은 지급보증 내역",
    "columns": ["보증처", "보증종류", "통화", "보증금액"],
    "rows": [
      ["서울보증보험(주)", "이행보증", "KRW", 1200000],
      ["건설공제조합", "계약이행보증", "KRW", 500000]
    ],
    "total_row": null,
    "footnote": "..."
  },

  "related_party_guarantees": null | {  // 시공사가 특수관계자(자회사·관계사 등)에게 제공한 지급보증/약정
    "title": "특수관계자에 대한 지급보증 약정",
    "columns": ["특수관계자 구분", "회사명", "지급보증 등 내역", "한도금액", "실행금액"],
    "rows": [
      ["관계기업", "OO도시개발(주)", "자금보충/연대보증", 500000, 200000]
    ],
    "total_row": ["합계", null, null, 500000, 200000]
  },

  "related_party_collateral": null | {  // 시공사가 특수관계자를 위해 제공한 담보자산
    "title": "특수관계자에 대한 담보제공자산",
    "columns": ["특수관계자 구분", "회사명", "담보제공자산", "담보권자", "담보제공내역", "장부금액"],
    "rows": [...],
    "total_row": [...]
  },

  "extra_tables": [  // 추가 표 (SOC 보증, 수분양자 중도금 보증, 채무인수 등) — 위에 안 들어가는 것만
    {
      "title": "부동산 PF의 중도금 대출 보증내역",
      "columns": ["구분", "공사건수", "대출한도", "보증금액", "대출잔액"],
      "rows": [...],
      "total_row": [...]
    }
  ]
}
```

## 핵심 규칙

1. **연결 우선**: 별도재무제표 데이터는 무시. 입력에 (별도) 표기가 있으면 해당 부분 스킵.
2. **당기만**: 보고서 기준 시점("당분기말"/"당기말"/"당반기말") 데이터만. "전기말" 컬럼 데이터는 제외.
3. **단위 정규화**: 출력 amount는 모두 **백만원** 기준 정수. 천원이면 1000으로 나누기, 억원이면 100을 곱하기, 결과는 반올림 정수.
4. **"다."가 PF가 아닐 수 있음**: 회사별로 "다."가 어음/수표(현대건설)일 수 있음. 그런 경우는 "다."를 무시하고 "라."에서 PF 정보 추출. "다."에 PF 종합요약표가 있으면 (HDC/대우/디엘건설형) 거기서 추출.
5. **빈 표는 null**: 데이터 없으면 해당 객체 자체를 null. 빈 rows 배열로 채우지 말 것.
6. **rows는 셀 값의 배열**: 각 row는 columns 길이와 동일한 배열. 숫자는 정수, 텍스트는 문자열, 비고/구분은 문자열.
7. **소계/합계 행은 total_row에 분리**: 표 본문 rows와 별도로 total_row 필드에 둠.
8. **추론 금지**: raw에 없는 항목은 만들지 말 것. 헷갈리면 null/빈 배열.
9. **summary_status의 is_subtotal**: 합계/소계 행만 true (예: "PF관련 연대보증, 자금보충 합계", "총 계").
10. **사업지/채무자명 등 긴 문자열**: 원문 그대로 보존. 줄임 금지.
11. **🔴 출력 분량 제어 — 매우 중요 (응답 한도 초과 시 CLI 실패)**:
    - PF 세부내역(정비/기타사업) 표 본문(rows)는 **최대 8행**까지만 출력. raw에 더 많은 행이 있으면 보증금액 큰 순으로 8행 선별 + `["기타(N건 통합)", "-", ..., 합계금액 합산]` 1행 추가.
    - 지급보증 4종 표 각각 본문(rows)는 **최대 8행**까지만. 초과 시 보증금액 큰 순 8행 + "기타(N건 통합)" 1행.
    - extra_tables는 **최대 2개**까지만. 중요도 낮은 표(주석성 표, 단순 합계 표)는 생략.
    - columns는 **최대 7개**로 제한. 중복/유사 컬럼은 통합.
    - **응답 전체 JSON은 6000 토큰 이내 엄수**. 초과 시 LLM CLI 응답이 잘려 실패함.
12. **지급보증 4종 표 추출** (raw에 있으면 반드시 출력):
    - **guarantees_provided** (제공한 지급보증): "타인(특수관계자 제외)을 위하여 제공한 지급보증" / "제공한 지급보증 내역" / "타인에게 제공한 지급보증" 표. 피보증처별 행 (rows 최대 12행, 초과 시 보증금액 큰 순 12행 + "기타(N건 통합)" 1행).
    - **guarantees_received** (제공받은 지급보증): "제공받은 지급보증" / "제공받고 있는 지급보증" / "보증기관으로부터 제공받은" 표. 보증처(서울보증보험·건설공제조합·기관 등)별 행.
    - **related_party_guarantees** (특수관계자 제공 지급보증): "특수관계자에게 제공한/제공하고 있는 지급보증" / "특수관계자를 위하여 제공하고 있는 지급보증 약정" / "특수관계자를 위하여 제공한 지급보증 등 내역" 표. 관계기업·종속기업·기타특수관계자별 행. **컬럼 예시: 특수관계자구분/회사명/지급보증 등 내역/한도액/실행금액**.
    - **related_party_collateral** (특수관계자 담보제공자산): "특수관계자를 위하여 담보로 제공하고 있는 자산" / "특수관계자에 대한 담보제공자산" / "특수관계자를 위하여 제공한 담보" 표. **컬럼 예시: 특수관계자구분/회사명/담보제공자산(또는 계정과목)/담보권자/담보제공내역/장부금액**.
    - **두 표는 본문 "바./사. 특수관계자를 위하여 제공하고 있는 자금보충 약정 등" 섹션에 (1) 담보제공자산 (2) 지급보증 약정 두 부분으로 나뉘어 등장**. (1)/(2) 또는 1)/2) 같은 번호 마커가 있을 수 있음. 두 표를 분리해서 각각 related_party_collateral / related_party_guarantees로 추출.
    - 각 표 raw에 있으면 반드시 분리 추출. 한 표를 두 필드에 중복 넣지 말 것.
    - 각 표 raw에 없으면 null. 헷갈리면 null. 추론 금지.
    - 헤더가 "수분양자/주택재개발조합/임차인/하도급업체" 같은 분류로 묶인 단일 표는 guarantees_provided로 분류 (대우건설형).
"""


def _build_contingencies_user_prompt(raw_text):
    """raw text를 LLM에 보낼 user prompt로 변환."""
    body = raw_text
    if len(body) > 80000:  # 자회사 통합 공시(GS건설 30KB+) + 지급보증 표 포함을 위해 확장
        body = body[:80000] + "\n... [truncated]"
    return f"=== 우발부채 raw text ===\n{body}"


def parse_contingencies_via_llm(raw_data, rcept_no=None):
    """raw text를 LLM에 보내 시트7 구조화 JSON으로 변환.
    캐시: rcept_no 기반 영구 캐시 (보고서 immutable).
    실패 시 None 반환.
    """
    if not raw_data:
        return None
    raw_text = raw_data.get("raw_text") if isinstance(raw_data, dict) else raw_data
    if not raw_text:
        return None

    # 캐시 조회
    cache_path = None
    if rcept_no:
        cache_path = _contingencies_cache_path(rcept_no)
        if os.path.exists(cache_path):
            try:
                with open(cache_path, "r", encoding="utf-8") as f:
                    cached = json.load(f)
                print(f"  [PF우발 LLM] 캐시 사용: {os.path.basename(cache_path)}")
                return cached
            except Exception:
                pass

    user_prompt = _build_contingencies_user_prompt(raw_text)
    print(f"  [PF우발 LLM] 호출 — raw {len(raw_text)}자, prompt {len(user_prompt)}자")

    # CLI 전용 (MAX 구독 사용, API credit 절약). raw 20KB+ + 지급보증 4종 표 출력 대비 timeout 2700s.
    text, _news, _err = _llm_call_claude_cli(
        CONTINGENCIES_SYSTEM_PROMPT, user_prompt,
        use_web_search=False, timeout_sec=2700)
    if not text:
        print(f"  [PF우발 LLM] 실패 — {_err or 'text None'}")
        return None

    # JSON 추출 + 파싱
    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    start = text.find("{")
    end = text.rfind("}")
    if start < 0 or end < 0 or end <= start:
        print("  [PF우발 LLM] JSON 블록 없음")
        return None
    json_str = text[start:end + 1]
    try:
        result = json.loads(json_str)
    except json.JSONDecodeError as e:
        print(f"  [PF우발 LLM] JSON 파싱 실패: {e}")
        return None

    # 최소 검증: 기대 키 구조 + 표/행 1개 이상 존재해야 캐시 저장
    if _validate_contingencies_output(result):
        if cache_path:
            os.makedirs(os.path.dirname(cache_path), exist_ok=True)
            try:
                with open(cache_path, "w", encoding="utf-8") as f:
                    json.dump(result, f, ensure_ascii=False, indent=2)
            except Exception:
                pass
    else:
        print("  [PF우발 LLM] 출력 검증 실패 (기대 키/표 없음) — 캐시 저장 생략")

    return result


_CONTINGENCIES_TABLE_KEYS = (
    "summary_status", "pf_details_redev", "pf_details_other", "pf_summary_table",
    "responsibility_completion", "guarantees_provided", "guarantees_received",
    "related_party_guarantees", "related_party_collateral",
)


def _validate_contingencies_output(parsed):
    """PF 우발부채 LLM 출력 최소 검증 — 캐시 저장 전 게이트.
    조건: dict + 스키마 기대 키 중 하나 이상 존재 + 표/행이 1개 이상."""
    try:
        if not isinstance(parsed, dict):
            return False
        known_keys = _CONTINGENCIES_TABLE_KEYS + ("extra_tables", "scope", "as_of_period", "unit", "intro_text")
        if not any(k in parsed for k in known_keys):
            return False
        for k in _CONTINGENCIES_TABLE_KEYS:
            v = parsed.get(k)
            if isinstance(v, dict) and (v.get("rows") or v.get("total_row")):
                return True
        for t in (parsed.get("extra_tables") or []):
            if isinstance(t, dict) and (t.get("rows") or t.get("total_row")):
                return True
        return False
    except Exception:
        return False


# ──────────────────────────────────────────────
# 시트1 회사의 개요 — LLM hybrid (웹검색 활성: 신용등급 최신)
# ──────────────────────────────────────────────
SHEET1_CACHE_DIR = os.path.join(SCRIPT_DIR, ".cache", "sheet1")
SHEET1_PROMPT_VERSION = "v2"


def _sheet1_cache_path(company_name, year, quarter):
    """시트1 캐시 경로 — 회사+시점+ISO주차 (신용등급 매주 갱신)."""
    week_key = _current_week_key()
    safe = re.sub(r'[\\/*?:"<>|]', "_", str(company_name))
    return os.path.join(SHEET1_CACHE_DIR,
                        f"{safe}_{year}_{quarter}_{week_key}_{SHEET1_PROMPT_VERSION}.json")


SHEET1_SYSTEM_PROMPT = """당신은 한국 건설사 시공사분석 보고서의 '회사의 개요' 섹션을 정확히 작성하는 분석가입니다.

입력으로 (1) DART /api/company.json 정형 데이터, (2) 사업보고서 본문의 회사개요/주주현황/직원현황 raw text, (3) 시공능력평가 순위·평가액, (4) 사업의 개요 본문이 주어집니다.
출력은 아래 스키마의 JSON 한 객체. 마크다운/설명/이모지/주석 금지. `{` 로 시작하고 `}` 로 끝남.

## 스키마

```
{
  "narrative": "본 사업의 시공사인 ○○○(이하 '시공사')은 19XX년 ... 종합건설회사로서 ...",
  "main_info": {
    "업체명": "현대건설(주)",
    "설립일": "1950.01.10",
    "대표자": "이한우",
    "주요주주": "현대자동차(주) (20.95%) / 현대모비스(주) (8.73%)",
    "시공능력": "2위 (2025년, 토건 시평액 14,953,851백만원)",
    "업종명": "도로 건설업",
    "기업규모": "대기업",
    "기업형태": "외부감사대상/상장법인",
    "자본금": 562052,
    "종업원수": "7,070명(기간제 2,384명 포함)",
    "브랜드명": "힐스테이트, 디에이치(THE H)",
    "신용등급": [
      {"날짜": "2025.09", "구분": "회사채", "등급": "AA-", "기관": "한국기업평가"},
      {"날짜": "2025.09", "구분": "전자단기사채", "등급": "AA-", "기관": "한국신용평가"}
    ],
    "본사주소": "서울특별시 종로구 율곡로 75",
    "사업자번호": "101-81-16293",
    "홈페이지": "http://www.hdec.kr"
  }
}
```

## 핵심 규칙

1. **narrative (서술문)**: 한 단락 250~400자. 다음 요소 순서로 자연스러운 문장.
   - 회사명 (이하 '시공사') + 설립연도 + 사업영역 (raw 사업의 개요에서 추출)
   - 주요 강점 (브랜드 / 시공경험 / 영업네트워크 등)
   - 시공능력평가 순위 — "(202X년 시공능력평가액 순위 N위)" 표기 필수
   - 비상장/상장폐지 등 특이사항 (디엘건설 사례) 있으면 한 문장 추가
2. **main_info — 15개 필드 모두 채울 것** (n/a 또는 "-" 회피, raw에서 적극 탐색):
   - **업체명**: company.json의 `corp_name` 그대로 (단, 정정 후 사명 변경 반영)
   - **설립일**: `est_dt` (YYYYMMDD) → "YYYY.MM.DD" 변환
   - **대표자**: `ceo_nm`
   - **주요주주**: VII. 주주에 관한 사항 raw에서 5%이상 주주만 (지분율 포함) — "이름 (X.XX%)" 형식, 여러 명은 ' / '로 구분, 최대 3명
   - **시공능력**: 입력 시평순위·평가액 사용. 형식 "N위 (YYYY년, 토건 시평액 X,XXX,XXX백만원)"
   - **업종명**: `induty_code` 5자리 한국표준산업분류 → 한글 업종명 변환 (41221=도로 건설업, 41112=주거용 건물 건설업, 411=건물 건설업, 412=토목 건설업 등). 모르면 "건설업"
   - **기업규모**: 자본금 ≥ 5,000억 또는 종업원수 ≥ 1000명 → "대기업", 그 외 "중견기업"/"중소기업"
   - **기업형태**: corp_cls(Y=유가증권, K=코스닥, N=코넥스, E=기타)에 따라 "외부감사대상/상장법인" 또는 "외감/비상장법인" 등. 디엘건설처럼 자회사면 "비상장/외감"
   - **자본금**: 입력 "시트2 BS 자본금" 줄이 있으면 그 값(백만원 정수)을 그대로 사용. 없으면 회사개요 raw에서 "자본금" 표 항목. 둘 다 없으면 null
   - **종업원수**: 직원현황 raw의 "합 계" / "합계" 행에서 "기간의 정함이 없는 근로자(정규직)" + "기간제근로자"의 인원수를 사용. 형식 "X,XXX명(기간제 Y명 포함)". 예: 정규 1,029 + 기간제 759 → "1,788명(기간제 759명 포함)". 단시간근로자는 합계에 포함하지 않음.
   - **브랜드명**: 사업개요 raw에서 자체 주택브랜드 (힐스테이트/디에이치/푸르지오/아이파크/e편한세상/THE H 등). 여러 개면 콤마.
   - **신용등급**: **🔵 웹검색으로 최신 등급 가져오기** — 한국기업평가/한국신용평가/NICE신용평가/한국신용정보의 회사채/전자단기사채/기업어음 등급. 가장 최근 평가일+구분+등급+기관 객체 배열. 최대 5개.
   - **본사주소**: `adres` 그대로
   - **사업자번호**: `bizr_no` "XXX-XX-XXXXX" 형식
   - **홈페이지**: `hm_url` (있으면)
3. **자본금/종업원수가 raw에 없으면 null**. 절대 추론 금지.
4. **신용등급 부재 시**: 빈 배열 `[]`. 비상장사 등 신용등급 없을 수 있음.
5. **출력 분량**: 응답 JSON 4000 토큰 이내. main_info 충실히, narrative는 간결히.
"""


def _build_sheet1_user_prompt(ctx):
    """ctx → user prompt."""
    parts = []
    bi = ctx.get("basic_info") or {}
    if bi:
        parts.append("=== DART /api/company.json (정형) ===")
        for k, v in bi.items():
            parts.append(f"  {k}: {v}")
    if ctx.get("shigong"):
        parts.append("\n=== 시공능력평가 ===")
        parts.append(f"  순위: {ctx['shigong'].get('rank')}, 토건 평가액: {ctx['shigong'].get('toggun_amount')}백만원, 연도: {ctx['shigong'].get('year')}")
    if ctx.get("bs_capital_million") is not None:
        parts.append(f"\n=== 시트2 BS 자본금 (백만원, 최신 시점) ===\n  자본금: {ctx['bs_capital_million']:,} 백만원")
    raw = ctx.get("raw") or {}
    if raw.get("company_overview"):
        parts.append("\n=== 사업보고서 1. 회사의 개요 raw ===")
        parts.append(raw["company_overview"])
    if raw.get("shareholders"):
        parts.append("\n=== 사업보고서 VII. 주주에 관한 사항 raw ===")
        parts.append(raw["shareholders"])
    if raw.get("employees"):
        parts.append("\n=== 사업보고서 직원 등의 현황 raw (직원 표 위주) ===")
        parts.append(raw["employees"])
    if ctx.get("business_overview_lines"):
        parts.append("\n=== 사업의 개요 (서술문 보강용) ===")
        # 너무 길면 자름
        bov = "\n".join(ctx["business_overview_lines"][:30])
        parts.append(bov[:3000])
    return "\n".join(parts)


def parse_sheet1_via_llm(ctx, company_name, chosen_period):
    """시트1 LLM 파서. 웹검색 활성 (신용등급 최신).
    ctx: {basic_info, shigong, raw{company_overview/shareholders/employees}, business_overview_lines}
    반환: {narrative, main_info} 또는 None.
    """
    if not ctx:
        return None

    year, quarter = chosen_period
    cache_path = _sheet1_cache_path(company_name, year, quarter)
    if os.path.exists(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                cached = json.load(f)
            print(f"  [시트1 LLM] 캐시 사용: {os.path.basename(cache_path)}")
            return cached
        except Exception:
            pass

    user_prompt = _build_sheet1_user_prompt(ctx)
    print(f"  [시트1 LLM] 호출 — prompt {len(user_prompt)}자, 웹검색=ON")

    text, _news, _err = _llm_call_claude_cli(
        SHEET1_SYSTEM_PROMPT, user_prompt,
        use_web_search=True, timeout_sec=900)
    if not text:
        print(f"  [시트1 LLM] 실패 — {_err or 'text None'}")
        return None

    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    start = text.find("{")
    end = text.rfind("}")
    if start < 0 or end < 0 or end <= start:
        print("  [시트1 LLM] JSON 블록 없음")
        return None
    json_str = text[start:end + 1]
    try:
        result = json.loads(json_str)
    except json.JSONDecodeError as e:
        print(f"  [시트1 LLM] JSON 파싱 실패: {e}")
        return None

    # 캐시 저장
    os.makedirs(os.path.dirname(cache_path), exist_ok=True)
    try:
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    return result


# ──────────────────────────────────────────────
# 시트9 시공사 종합의견 — LLM hybrid (시트1~8 종합)
# ──────────────────────────────────────────────
SHEET9_PROMPT_VERSION = "v2"  # v2: 웹검색 활성 + 분량 확대 + 회사 뉴스 통합
SHEET9_CACHE_DIR = os.path.join(SCRIPT_DIR, ".cache", "sheet9")

SHEET9_SYSTEM_PROMPT = """당신은 한국 건설사 시공사분석 보고서의 마지막 섹션 '시공사 종합의견'을 작성하는 신용분석가입니다.

입력으로 시공사의 시트1~8 핵심 데이터(회사 개요·시공능력·신용등급·재무비율·BS/IS 변동·매출구성·수주잔고·차입금·PF 우발부채·peer 비교)가 주어집니다.
또한 **웹검색 툴이 활성**되어 있어 최근 뉴스(대형 수주, 영업손실/충당금 적립, PF 사고, 신용등급 변동, 사업 전략 변화, 자회사 흡수합병, 안전사고 등)를 조회할 수 있습니다.
이를 종합해 **그 회사에만 해당되는 개별화된 주제 2개**를 선정해 각각 한 단락으로 작성하고, 마지막에 두 주제를 종합한 종합의견 단락을 추가합니다.

출력은 아래 스키마의 JSON 한 객체. 마크다운/설명/이모지/주석 금지. `{` 로 시작하고 `}` 로 끝남.

## 스키마

```
{
  "topics": [
    {"title": "수주잔고 확대와 사우디 인프라 사업 가시화", "body": "시공사의 2025년 말 기준 ... 으로 판단됩니다."},
    {"title": "재무구조와 단기차입금 급증 리스크", "body": "2025년 말 기준 시공사의 부채비율은 ... 으로 판단됩니다."}
  ],
  "summary": "종합적으로 시공사는 ... 으로 평가됩니다. 향후 ... 가 핵심 변수가 될 것으로 보이며, ... 으로 판단됩니다."
}
```

## 핵심 규칙

1. **주제 2개 선정 — 그 회사 고유의 키워드 포함 필수**:
   - 일반 카테고리(매출/수주잔고/재무구조/운전자본/수익성/PF/peer/신용등급) 중 변동이 크거나 두드러진 것 선택.
   - **그 회사만의 특이 사건/프로젝트/사업 전략을 제목과 본문에 반영**하여 개별화. 예시:
     · 현대건설 → "사우디 리야드-쿠드미 송전선로 등 해외 인프라 수주 확대"
     · 현대엔지니어링 → "수주 셧다운 영향과 안전 경영 체계 재정비"
     · 디엘건설 → "DL이앤씨 흡수합병 직전 대손 충당 선반영"
     · 대우건설 → "주택건축 매출 둔화와 자체사업 재고 확대"
     · 삼성물산 → "건설/상사 사업 포트폴리오 분산"
   - 일반적인 제목("재무구조와 최근 리스크")은 가능한 피하고 회사 고유 키워드 포함.
2. **웹검색 활용** (필수, 출처 인용 없이 사실 반영):
   - 회사명+"수주" / "신용등급" / "회사채" / "충당금" / "영업손실" / "PF" / "사고" / "합병" 키워드로 최근 1년 이내 뉴스 1-3건 조회.
   - 검증된 사실(공시/대형사 보도)만 반영. 루머/단정 표현은 배제.
   - **출처 인용·매체명 직접 언급 금지** ("언론에 따르면", "○○일보 보도" 등 ❌). 자연스럽게 배경에 녹이기.
3. **각 topic.body**: 350~550자, 한 단락. 패턴.
   - 시작: "시공사의 YYYY년 N분기 말 기준 ..." 또는 "시공사는 ..."
   - 시트1~8 핵심 수치 (절댓값 + 변동률) + 회사 고유 사건/프로젝트/이슈 자연스럽게 결합.
   - 원인/배경 해석에 뉴스 맥락 반영.
   - 마무리: "...로 판단됩니다", "...로 평가됩니다", "...으로 분석됩니다", "...로 보입니다" 중 하나.
4. **summary**: 300~500자, 한 단락.
   - 시작: "종합적으로 시공사는 ..." 또는 "종합하면 시공사는 ..."
   - 두 topic 종합 + 강점/우려 균형 + 향후 모니터링 포인트(2-3개) + 회사 고유 변수 명시.
   - 마무리: "...지속적인 모니터링이 필요할 것으로 판단됩니다." 또는 "...핵심 변수가 될 것으로 판단됩니다."
5. **문체**: 정중한 분석 톤. "긍정적/다만/한편/우려/안정적/선제적" 등 균형 표현.
6. **숫자 표기**: 매출/수주잔고 큰 단위는 "X조 Y,XXX억원" 또는 "X,XXX억원". 변동률은 "+X.X%" / "-X.X%". 배율은 "X.X배". 비율은 "X.X%".
7. **금지**:
   - 추측/단정 표현("틀림없이", "확실히") ❌
   - 시공사 이름 직접 호명 ❌ (항상 "시공사")
   - 매체/출처 직접 인용 ❌
   - 수치 없는 모호한 평가 ❌
   - 일반론적 제목 (회사 고유 사건/프로젝트 이름 없는 제목) 가급적 회피
8. **출력 분량**: 응답 JSON 4000 토큰 이내. body+summary 합쳐 1000~1600자.
"""


def _sheet9_cache_path(company_name, year, quarter):
    """시트9 캐시 경로 — 회사+시점+ISO주차+버전 (뉴스 매주 갱신)."""
    week_key = _current_week_key()
    safe = re.sub(r'[\\/*?:"<>|]', "_", str(company_name))
    return os.path.join(SHEET9_CACHE_DIR,
                        f"{safe}_{year}_{quarter}_{week_key}_{SHEET9_PROMPT_VERSION}.json")


def _build_sheet9_context(company_name, chosen_period,
                            bs_data=None, is_data=None, ratio_data=None,
                            bs_periods=None, is_periods=None, ratio_periods=None,
                            business_sections=None, sales_data=None,
                            borrowings_data=None, contingencies_data=None,
                            sheet1_data=None, shigong_info=None,
                            peer_summary=None):
    """시트9 LLM ctx — 시트1~8 핵심 데이터 종합."""
    year, quarter = chosen_period
    cur_p = (year, quarter)
    prev_p = bs_periods[1] if bs_periods and len(bs_periods) > 1 else None

    ctx = {
        "회사": company_name,
        "기준시점": period_label(year, quarter),
    }

    # 시트1 — 시공능력/신용등급/주요 정보
    if sheet1_data:
        mi = (sheet1_data.get("main_info") or {})
        ctx["시트1"] = {
            "시공능력": mi.get("시공능력"),
            "신용등급": mi.get("신용등급"),
            "기업규모": mi.get("기업규모"),
            "기업형태": mi.get("기업형태"),
            "주요주주": mi.get("주요주주"),
            "브랜드명": mi.get("브랜드명"),
        }
    elif shigong_info and shigong_info.get("rank"):
        ctx["시트1"] = {
            "시공능력": f"{shigong_info['rank']}위 (토건 시평액 {shigong_info.get('toggun_amount', 0):,}백만원)"
        }

    # 시트2 — 매출/영업이익/자산/부채 변동
    s2 = {}
    if is_data and is_periods:
        cur_is = is_periods[0]
        # 전년 동기(동일 분기) 우선. 없으면 직전 연간 — 이 경우 누적 N개월 vs 12개월이라
        # 증감률을 산출하면 LLM이 허위 '감소'를 서술하게 되므로 값만 병기.
        prev_is, is_yoy = _select_is_comparison_period(is_periods)

        def _isv(kw, p):
            return _get(is_data, kw, p) if p else None

        def _pct(c, p):
            if c is None or p is None or p == 0:
                return None
            return round((c - p) / abs(p) * 100, 1)

        매출_cur = _isv("매출액", cur_is)
        매출_prev = _isv("매출액", prev_is)
        영업_cur = _isv("영업이익", cur_is)
        영업_prev = _isv("영업이익", prev_is)
        months = _MONTHS_BY_Q.get(cur_is[1], 12)
        s2["매출액_백만"] = round(매출_cur / 1_000_000) if 매출_cur else None
        s2["영업이익_백만"] = round(영업_cur / 1_000_000) if 영업_cur else None
        if is_yoy:
            s2["매출액_변동pct"] = _pct(매출_cur, 매출_prev)
            s2["영업이익_변동pct"] = _pct(영업_cur, 영업_prev)
        elif prev_is is not None:
            s2["당기_기간"] = f"누적 {months}개월" if months < 12 else "12개월"
            s2["매출액_직전연간(12개월)_백만"] = round(매출_prev / 1_000_000) if 매출_prev else None
            s2["영업이익_직전연간(12개월)_백만"] = round(영업_prev / 1_000_000) if 영업_prev else None
            s2["기간비교주의"] = (f"당기(누적 {months}개월)와 직전 연간(12개월)은 기간이 달라 "
                              "직접 비교·증감률 산출 불가 — 감소/증가로 서술하지 말 것")
        매출총_cur = _isv("매출총이익", cur_is)
        s2["매출총이익_백만"] = round(매출총_cur / 1_000_000) if 매출총_cur else None

    if bs_data and bs_periods:
        cur_bs = bs_periods[0]
        prev_bs = bs_periods[1] if len(bs_periods) > 1 else None

        def _bsv(kw, p):
            return _get(bs_data, kw, p) if p else None

        def _pct(c, p):
            if c is None or p is None or p == 0:
                return None
            return round((c - p) / abs(p) * 100, 1)

        # 운전자본 핵심 항목
        for kw in ["자산총계", "부채총계", "자본총계", "유동자산", "유동부채",
                   "매출채권", "미청구공사", "재고자산", "초과청구공사", "계약부채",
                   "단기차입금", "장기차입금", "사채", "현금및현금성자산"]:
            c = _bsv(kw, cur_bs)
            p = _bsv(kw, prev_bs)
            if c is not None:
                s2[f"{kw}_백만"] = round(c / 1_000_000)
                pct = _pct(c, p)
                if pct is not None and abs(pct) >= 5:
                    s2[f"{kw}_변동pct"] = pct
    if s2:
        ctx["시트2"] = s2

    # 시트3 — 재무비율
    if ratio_data and ratio_periods:
        cur_r = ratio_periods[0]
        prev_r = ratio_periods[1] if len(ratio_periods) > 1 else None

        def _rv(kw, p):
            return _get(ratio_data, kw, p) if p else None

        s3 = {}
        for kw in ["유동비율", "부채비율", "차입금의존도", "이자보상배율",
                   "자기자본비율", "매출총이익률", "영업이익률", "EBITDA마진율",
                   "매출액증가율", "영업이익증가율"]:
            c = _rv(kw, cur_r)
            p = _rv(kw, prev_r)
            if isinstance(c, (int, float)):
                s3[kw] = round(c, 2)
                if isinstance(p, (int, float)):
                    s3[f"{kw}_전기"] = round(p, 2)
                    s3[f"{kw}_변동pp"] = round(c - p, 2)
        if s3:
            ctx["시트3"] = s3

    # 시트5 — 매출구성/수주잔고
    if sales_data:
        s5 = {}
        segs = sales_data.get("segments") or []
        if segs and segs[0].get("amounts"):
            # 첫 기간(현재) 부문별 비중
            n = len(segs[0]["amounts"])
            if n > 0:
                seg_summary = []
                for seg in segs[:5]:
                    name = seg.get("segment")
                    amts = seg.get("amounts") or []
                    ratios = seg.get("ratios") or []
                    if name and amts and amts[0] is not None:
                        item = {"부문": name, "매출_백만": round(amts[0])}
                        if ratios and ratios[0] is not None:
                            item["비중pct"] = round(ratios[0], 1)
                        seg_summary.append(item)
                s5["부문별"] = seg_summary
        ob = sales_data.get("order_backlog") or []
        if ob:
            cur_b = ob[0]
            prev_b = ob[1] if len(ob) > 1 else None
            v_cur = cur_b.get("value")
            v_prev = prev_b.get("value") if prev_b else None
            if v_cur:
                s5["수주잔고_백만"] = round(v_cur)
                if v_prev:
                    s5["수주잔고_변동pct"] = round((v_cur - v_prev) / abs(v_prev) * 100, 1)
            mult = cur_b.get("multiple")
            if isinstance(mult, (int, float)):
                s5["수주잔고매출배수"] = round(mult, 2)
        if s5:
            ctx["시트5"] = s5

    # 시트6 — 차입금/사채 합계
    if borrowings_data:
        s6 = {}
        st = borrowings_data.get("short_term_borrowings") or {}
        lt = borrowings_data.get("long_term_borrowings") or {}
        bd = borrowings_data.get("bonds") or {}
        if isinstance(st.get("total"), (int, float)):
            s6["단기차입_백만"] = round(st["total"])
        if isinstance(lt.get("total"), (int, float)):
            s6["장기차입_백만"] = round(lt["total"])
        if isinstance(bd.get("total"), (int, float)):
            s6["사채_백만"] = round(bd["total"])
        smt = borrowings_data.get("summary_table") or {}
        if isinstance(smt.get("total"), (int, float)):
            s6["금융부채합계_백만"] = round(smt["total"])
        if s6:
            ctx["시트6"] = s6

    # 시트7 — PF 우발부채 요약
    if contingencies_data:
        s7 = {}
        ss = contingencies_data.get("summary_status") or []
        if ss:
            # 합계 또는 전체 PF 보증
            for it in ss:
                if not isinstance(it, dict):
                    continue
                lab = it.get("label") or ""
                amt = it.get("amount")
                if isinstance(amt, (int, float)):
                    if "합계" in lab or "총" in lab or "PF" in lab:
                        s7[lab] = round(amt)
                        if len(s7) >= 5:
                            break
        if s7:
            ctx["시트7"] = s7

    # 시트4 — peer 비교 요약 (선택)
    if peer_summary:
        ctx["시트4"] = peer_summary

    # 사업 변화 단서 (수주 변동, 사업개요 핵심)
    if business_sections:
        oc = business_sections.get("order_changes") or {}
        ch = {}
        for key in ("new_projects", "increased", "decreased", "removed_projects"):
            arr = oc.get(key) or []
            if arr:
                ch[key] = [it.get("name") for it in arr[:3] if isinstance(it, dict)][:3]
        if ch:
            ctx["수주변화"] = ch

    return ctx


def parse_sheet9_via_llm(ctx, company_name, chosen_period):
    """시트9 LLM 파서. 웹검색 활성 (시트1~8 데이터 종합 + 최신 동향 검색).
    반환: {topics: [...], summary: ...} 또는 None."""
    if not ctx:
        return None
    year, quarter = chosen_period
    cache_path = _sheet9_cache_path(company_name, year, quarter)
    if os.path.exists(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                cached = json.load(f)
            print(f"  [시트9 LLM] 캐시 사용: {os.path.basename(cache_path)}")
            return cached
        except Exception:
            pass

    user_prompt = "## 시트1~8 핵심 데이터\n\n" + json.dumps(ctx, ensure_ascii=False, indent=2)
    print(f"  [시트9 LLM] 호출 — prompt {len(user_prompt)}자, 웹검색=ON")

    text, _news, _err = _llm_call_claude_cli(
        SHEET9_SYSTEM_PROMPT, user_prompt,
        use_web_search=True, timeout_sec=900)
    if not text:
        print(f"  [시트9 LLM] 실패 — {_err or 'text None'}")
        return None

    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    start = text.find("{")
    end = text.rfind("}")
    if start < 0 or end < 0 or end <= start:
        print("  [시트9 LLM] JSON 블록 없음")
        return None
    try:
        result = json.loads(text[start:end + 1])
    except json.JSONDecodeError as e:
        print(f"  [시트9 LLM] JSON 파싱 실패: {e}")
        return None

    # 캐시 저장
    os.makedirs(os.path.dirname(cache_path), exist_ok=True)
    try:
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    return result


def _build_ratio_context(company_name, ratio_data, ratio_periods,
                          bs_data=None, is_data=None, bs_periods=None, is_periods=None,
                          business_sections=None):
    """섹션3 LLM 프롬프트용 컨텍스트 추출."""
    cur_p = ratio_periods[0] if ratio_periods else None
    prev_p = ratio_periods[1] if len(ratio_periods) > 1 else None

    def rv(kw, p):
        return _get(ratio_data, kw, p)

    def bsv(kw, p):
        return _get(bs_data, kw, p) if bs_data else None

    def isv(kw, p):
        return _get(is_data, kw, p) if is_data else None

    def _pair(kw):
        c = rv(kw, cur_p)
        p = rv(kw, prev_p) if prev_p else None
        return {
            "cur": round(c, 2) if isinstance(c, (int, float)) else None,
            "prev": round(p, 2) if isinstance(p, (int, float)) else None,
            "change_pp": _ratio_change(c, p),
        }

    안정성 = {
        "유동비율": _pair("유동비율"),
        "부채비율": _pair("부채비율"),
        "차입금의존도": _pair("차입금의존도"),
        "이자보상배율": _pair("이자보상배율"),
        "자기자본비율": _pair("자기자본비율"),
    }
    성장성 = {
        "매출액증가율": rv("매출액증가율", cur_p),
        "영업이익증가율": rv("영업이익증가율", cur_p),
    }
    수익성 = {
        "매출총이익률": _pair("매출총이익률"),
        "영업이익률": _pair("영업이익률"),
        "EBITDA마진율": _pair("EBITDA마진율"),
    }

    # BS/IS 원인 단서
    bs_cur = bs_periods[0] if bs_periods else None
    bs_prev = bs_periods[1] if bs_periods and len(bs_periods) > 1 else None
    is_cur = is_periods[0] if is_periods else None
    # 전년 동기(동일 분기) 우선, 없으면 직전 연간 (이 경우 직접 비교 산출 금지)
    is_prev, is_yoy = _select_is_comparison_period(is_periods) if is_periods else (None, False)

    def _pct_change(c, p):
        if c is None or p is None or p == 0:
            return None
        return round((c - p) / abs(p) * 100, 1)

    원인단서 = {}
    if bs_data and bs_cur and bs_prev:
        for kw in ["매입채무", "계약부채", "매출채권", "미청구공사",
                   "단기차입금", "장기차입금", "사채", "초과청구공사"]:
            c = bsv(kw, bs_cur)
            p = bsv(kw, bs_prev)
            chg = _pct_change(c, p)
            if chg is not None and abs(chg) >= 10:
                원인단서[f"{kw}_변동률_pct"] = chg

    if is_data and is_cur and is_prev:
        months = _MONTHS_BY_Q.get(is_cur[1], 12)
        if is_yoy:
            for kw in ["매출원가율", "판관비율"]:
                c = isv(kw, is_cur)
                p = isv(kw, is_prev)
                if c is not None and p is not None:
                    원인단서[f"{kw}_변동pp"] = round(c - p, 2)
            for kw in ["판매및관리비", "금융비용"]:
                c = isv(kw, is_cur)
                p = isv(kw, is_prev)
                chg = _pct_change(c, p)
                if chg is not None and abs(chg) >= 10:
                    원인단서[f"{kw}_변동률_pct"] = chg
        else:
            # 누적 N개월 vs 직전 연간 12개월 — 변동pp/변동률 산출 금지, 값만 병기
            원인단서["기간비교주의"] = (f"손익 항목의 당기(누적 {months}개월)와 직전 연간(12개월)은 "
                                  "기간이 달라 증감률·변동pp 직접 비교 불가")
            for kw in ["매출원가율", "판관비율"]:
                c = isv(kw, is_cur)
                p = isv(kw, is_prev)
                if c is not None:
                    원인단서[f"{kw}_당기(누적 {months}개월)_pct"] = round(c, 2)
                if p is not None:
                    원인단서[f"{kw}_직전연간(12개월)_pct"] = round(p, 2)
            for kw in ["판매및관리비", "금융비용"]:
                c = isv(kw, is_cur)
                p = isv(kw, is_prev)
                if isinstance(c, (int, float)):
                    원인단서[f"{kw}_당기(누적 {months}개월)_백만"] = round(c / 1_000_000)
                if isinstance(p, (int, float)):
                    원인단서[f"{kw}_직전연간(12개월)_백만"] = round(p / 1_000_000)

    # 주요 프로젝트
    if business_sections:
        order_changes = business_sections.get("order_changes") or {}
        projs = []
        for key in ("new_projects", "increased", "top_by_balance"):
            for it in order_changes.get(key, [])[:2]:
                name = it.get("name") if isinstance(it, dict) else None
                if name and name not in projs:
                    projs.append(name)
            if len(projs) >= 4:
                break
        if projs:
            원인단서["주요프로젝트"] = projs[:4]

    # 원재료 단가 변동 (전기/전전기 대비) — 사업보고서 '원재료 및 생산설비' 주석에서 추출
    원재료_변동 = []
    if business_sections:
        for mat in business_sections.get("raw_material_prices") or []:
            entry = {
                "자재": mat.get("자재"),
                "당기": mat.get("당기"),
                "단위": mat.get("단위"),
            }
            yoy = mat.get("전기대비")
            y2y = mat.get("전전기대비")
            if yoy is not None:
                entry["전기대비_pct"] = round(yoy * 100, 1)
            if y2y is not None:
                entry["전전기대비_pct"] = round(y2y * 100, 1)
            원재료_변동.append(entry)

    ctx = {
        "회사": company_name,
        "기준시점": period_label(*cur_p) if cur_p else "",
        "전기": period_label(*prev_p) if prev_p else "",
        "안정성": 안정성,
        "성장성": 성장성,
        "수익성": 수익성,
        "원인단서": 원인단서,
    }
    if 원재료_변동:
        ctx["원재료_변동"] = 원재료_변동
    return ctx


def _current_week_key():
    """ISO 주 단위 키 (YYYY-WNN) — 뉴스 캐시 TTL 자연 갱신용."""
    from datetime import date
    iso = date.today().isocalendar()
    return f"{iso[0]}-W{iso[1]:02d}"


def _cache_key(context):
    import hashlib
    import json as _json
    blob = (PROMPT_VERSION + "|" + _current_week_key() + "|" +
            _json.dumps(context, ensure_ascii=False, sort_keys=True, default=str))
    return hashlib.sha1(blob.encode("utf-8")).hexdigest()[:12]


def _cache_path(company_name, 기준시점, key):
    safe = re.sub(r'[\\/*?:"<>|]', "_", company_name)
    safe_p = re.sub(r'[\\/*?:"<>|\s]', "_", 기준시점 or "unknown")
    return os.path.join(LLM_CACHE_DIR, f"{safe}_{safe_p}_{key}.json")


def _cache_load(path):
    if os.path.exists(path):
        try:
            import json as _json
            with open(path, "r", encoding="utf-8") as f:
                return _json.load(f)
        except Exception:
            return None
    return None


def _cache_save(path, payload):
    import json as _json
    os.makedirs(os.path.dirname(path), exist_ok=True)
    try:
        with open(path, "w", encoding="utf-8") as f:
            _json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [캐시 저장 실패] {e}")


def _build_llm_prompt(context):
    import json as _json
    system = (
        "당신은 한국 건설사 재무분석 전문가입니다. "
        "DART 공시 재무데이터를 바탕으로 시공사분석 보고서의 '재무비율 분석' 섹션을 작성합니다. "
        "보고서 고객은 건설 프로젝트 발주처 및 금융기관 실사 담당자입니다.\n\n"
        "작성 절차:\n"
        "STEP 1. web_search 툴로 해당 시공사의 최근 3년간 주요 뉴스를 검색합니다. 검색 쿼리는 한국어로 구성하며, "
        "회사명과 함께 '수주', '신용등급', '회사채', '손실', '충당금', 'PF', '우발채무', '합병', '상장폐지' 등의 키워드를 "
        "조합해 2~3회 검색. (예: '대우건설 수주 2024', '대우건설 해외 손실 충당금', '대우건설 PF 우발채무').\n"
        "STEP 2. 검색 결과 중 다음 카테고리만 선별하여 재무분석 원인 해석에 활용합니다:\n"
        "  - 대형 수주·계약 체결/해지 (수천억 이상)\n"
        "  - 신용등급 변동, 회사채 발행\n"
        "  - 해외 프로젝트 손실·충당금·대손 설정\n"
        "  - PF 우발채무, 법적 분쟁, 부도·회생 우려\n"
        "  - 지배구조 변화 (합병·편입·상장폐지)\n"
        "  제외: 주가 변동, 단순 인사, 홍보성 뉴스.\n"
        "STEP 3. 아래 작성 규칙에 따라 3개 서브섹션을 작성합니다. 선별된 뉴스는 원인 해석의 '배경 컨텍스트'로만 "
        "자연스럽게 녹입니다. 출처 인라인 인용(언론사명, URL) 금지. '~으로 알려졌습니다', '언론 보도에 따르면~', "
        "'~으로 전해집니다' 등의 간접 화법을 사용하되, 남발하지 말고 관련성 높은 경우 1~2회만 활용.\n\n"
        "작성 규칙:\n"
        "1) 3개 서브섹션을 각각 한 문단으로 작성: (안정성비율 / 성장성비율 / 수익성비율). 각 문단 약 250~500자.\n"
        "2) 문체: 서술형, 불릿 금지. '~하였습니다', '~판단됩니다', '~으로 해석됩니다' 등 공시 보고서 톤.\n"
        "3) 회사는 '시공사'로 지칭(회사명 반복 금지). 마지막에 '지속적인 모니터링이 필요할 것으로 판단됩니다' 류 전망 포함 가능.\n\n"
        "단위 표기 규칙 (엄격):\n"
        "- 유동비율·부채비율·차입금의존도·자기자본비율·매출원가율·판관비율·영업이익률·매출총이익률·EBITDA마진율: `%` 단위, 변동은 `%p` 사용 가능.\n"
        "- 이자보상배율: `배` 단위. 변동은 '몇 배 상승/하락' 또는 '전년 X배 → 당기 Y배' 형태로만 서술하고, 절대로 `%p` 붙이지 말 것.\n"
        "- 수치 비교는 `%p` 남발을 피하고 샘플처럼 '전년(X%) 대비 ~수준/~하락' 형태를 섞어 자연스럽게 쓸 것.\n\n"
        "섹션별 역할 분리 (엄수 — 중복 금지):\n"
        "- 안정성비율: 유동성·레버리지·자기자본·이자부담 관점. BS 계정(매입채무·계약부채·단/장기차입금·사채·매출채권·미청구공사) 변동으로 원인 해석. 원가율·판관비 언급 금지. 뉴스 맥락은 신용등급·회사채·PF 관련 건에 한해 활용.\n"
        "- 성장성비율: 매출액증가율·영업이익증가율 중심. 외형 변화를 수주잔고·사업부문·기저효과·주요 프로젝트로 해석. 원가율·마진율 수치는 이 섹션에서 다루지 말 것. 뉴스 맥락은 대형 수주·계약 관련 건에 한해 활용.\n"
        "- 수익성비율: 매출총이익률·영업이익률·EBITDA마진율 중심. 매출원가율·판관비율 변동으로 원인 해석하고, 원자재·대손·고정비·해외사업 손실 등 마진 관련 요인만 언급. 뉴스 맥락은 해외 손실·충당금·대손 관련 건에 한해 활용. "
        "'원재료_변동' 필드가 제공된 경우 반드시 활용 — 주요 원자재(철근·후판·레미콘·시멘트 등) 중 변동폭 큰 1~2개를 "
        "'철근 단가 전기 대비 X.X% 하락' 형태로 구체 수치와 함께 수익성 해석에 연결 "
        "(예: 원재료 단가 하락 → 매출원가율 개선 기여, 상승 → 매출원가 부담 증가). "
        "변동률이 ±2% 미만인 자재는 언급 생략.\n\n"
        "기타:\n"
        "- 원인 해석은 반드시 제공된 '원인단서'(BS/IS 계정 변동) 또는 선별된 뉴스에 기반해 추론. 근거 없이 지어내지 말 것.\n"
        "- 검색 결과가 없거나 관련성이 낮으면 뉴스 인용 없이 숫자 기반으로만 작성 (품질 우선, 억지 삽입 금지).\n"
        "- 출력은 반드시 JSON 형식: {\"안정성\": \"...\", \"성장성\": \"...\", \"수익성\": \"...\"}. 다른 텍스트·마크다운 금지."
    )

    fewshot_blocks = []
    for ex in FEWSHOT_EXAMPLES:
        ctx_json = _json.dumps({
            "회사": ex["회사"],
            "기준시점": ex["기준시점"],
            "전기": ex["전기"],
            **ex["컨텍스트"],
        }, ensure_ascii=False, indent=2)
        out_json = _json.dumps(ex["출력"], ensure_ascii=False, indent=2)
        fewshot_blocks.append(f"[입력]\n{ctx_json}\n\n[출력]\n{out_json}")

    fewshot_text = "\n\n---\n\n".join(fewshot_blocks)
    target_json = _json.dumps(context, ensure_ascii=False, indent=2)
    user = (
        f"아래 예시 2건을 참고하여 동일한 톤·구조로 작성해 주세요.\n\n"
        f"=== 예시 ===\n\n{fewshot_text}\n\n"
        f"=== 작성 대상 ===\n\n[입력]\n{target_json}\n\n[출력]\n"
    )
    return system, user


def _extract_text_and_news(resp):
    """Claude 응답에서 본문 텍스트와 웹검색 결과 메타데이터 분리 추출."""
    text_parts = []
    news_records = []
    for b in resp.content:
        btype = getattr(b, "type", None)
        if btype == "text" and hasattr(b, "text"):
            text_parts.append(b.text)
        elif btype == "server_tool_use" and getattr(b, "name", "") == "web_search":
            q = None
            inp = getattr(b, "input", None) or {}
            if isinstance(inp, dict):
                q = inp.get("query")
            news_records.append({"type": "query", "query": q})
        elif btype == "web_search_tool_result":
            content = getattr(b, "content", None)
            if isinstance(content, list):
                for item in content:
                    url = getattr(item, "url", None) or (item.get("url") if isinstance(item, dict) else None)
                    title = getattr(item, "title", None) or (item.get("title") if isinstance(item, dict) else None)
                    if url or title:
                        news_records.append({"type": "result", "title": title, "url": url})
    return "".join(text_parts).strip(), news_records


def _save_news_audit(company_name, kind, news_records):
    """웹검색 감사 로그 저장."""
    if not news_records:
        return
    import json as _json
    from datetime import datetime
    os.makedirs(NEWS_CACHE_DIR, exist_ok=True)
    safe = re.sub(r'[\\/*?:"<>|]', "_", company_name)
    path = os.path.join(NEWS_CACHE_DIR, f"{safe}_{kind}_{_current_week_key()}.json")
    try:
        with open(path, "w", encoding="utf-8") as f:
            _json.dump({
                "회사": company_name,
                "종류": kind,
                "수집시각": datetime.now().isoformat(timespec="seconds"),
                "주차": _current_week_key(),
                "검색기록": news_records,
            }, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [뉴스감사 저장 실패] {e}")


def _llm_generate_section3(context):
    """시트3 서술문 LLM 생성. CLI 우선 / API 폴백. 실패 시 None."""
    system, user = _build_llm_prompt(context)

    last_err = None
    for attempt in range(LLM_MAX_RETRIES + 1):
        text, news = _llm_invoke(system, user, use_web_search=WEB_SEARCH_ENABLED, max_tokens=4000)
        if text is None:
            last_err = "LLM 호출 실패 (모든 백엔드)"
            print(f"  [LLM 시트3] 시도 {attempt+1} 실패")
            continue
        if news:
            _save_news_audit(context.get("회사", "unknown"), "section3", news)
        try:
            import json as _json
            start = text.find("{")
            end = text.rfind("}")
            if start < 0 or end < 0:
                raise ValueError(f"JSON 경계 없음: {text[:200]}")
            parsed = _json.loads(text[start:end + 1])
            for k in ("안정성", "성장성", "수익성"):
                if k not in parsed or not isinstance(parsed[k], str) or len(parsed[k]) < 50:
                    raise ValueError(f"필드 누락/짧음: {k}")
            return parsed
        except Exception as e:
            last_err = e
            print(f"  [LLM 시트3] 파싱 실패 시도 {attempt+1}: {e}")
    print(f"  [LLM 시트3] 최종 실패 → 규칙 기반 폴백 ({last_err})")
    return None


def _build_section2_supplement_context(company_name, bs_data, is_data, bs_periods, is_periods):
    """시트2 뉴스 보충 단락용 요약 컨텍스트 (간결하게)."""
    cur_bs = bs_periods[0] if bs_periods else None
    prev_bs = bs_periods[1] if bs_periods and len(bs_periods) > 1 else None
    cur_is = is_periods[0] if is_periods else None
    # 전년 동기(동일 분기) 우선, 없으면 직전 연간 (직접 비교 산출 금지)
    prev_is, is_yoy = _select_is_comparison_period(is_periods) if is_periods else (None, False)

    def _bs(kw, p):
        return _get(bs_data, kw, p) if bs_data and p else None

    def _is(kw, p):
        return _get(is_data, kw, p) if is_data and p else None

    def _pct(c, p):
        if c is None or p is None or p == 0:
            return None
        return round((c - p) / abs(p) * 100, 1)

    rev_cur = _is("매출액", cur_is)
    rev_prev = _is("매출액", prev_is)
    op_cur = _is("영업이익", cur_is)
    op_prev = _is("영업이익", prev_is)
    asset_cur = _bs("자산총계", cur_bs)
    debt_cur = _bs("부채총계", cur_bs)

    ctx = {
        "회사": company_name,
        "기준시점": period_label(*cur_bs) if cur_bs else "",
        "매출액_억": round(rev_cur / 1e8) if isinstance(rev_cur, (int, float)) else None,
        "영업이익_억": round(op_cur / 1e8) if isinstance(op_cur, (int, float)) else None,
        "자산총계_억": round(asset_cur / 1e8) if isinstance(asset_cur, (int, float)) else None,
        "부채총계_억": round(debt_cur / 1e8) if isinstance(debt_cur, (int, float)) else None,
    }
    if is_yoy:
        ctx["매출액_증감률"] = _pct(rev_cur, rev_prev)
        ctx["영업이익_증감률"] = _pct(op_cur, op_prev)
    elif prev_is is not None and cur_is is not None:
        months = _MONTHS_BY_Q.get(cur_is[1], 12)
        ctx["당기_기간"] = f"누적 {months}개월"
        ctx["매출액_직전연간(12개월)_억"] = round(rev_prev / 1e8) if isinstance(rev_prev, (int, float)) else None
        ctx["영업이익_직전연간(12개월)_억"] = round(op_prev / 1e8) if isinstance(op_prev, (int, float)) else None
        ctx["기간비교주의"] = (f"당기(누적 {months}개월)와 직전 연간(12개월)은 기간이 달라 "
                          "직접 비교·증감률 서술 불가")
    return ctx


def _llm_generate_section2_supplement(ctx):
    """시트2 기존 서술 뒤에 붙일 뉴스 기반 '최근 동향' 보충 단락 생성. CLI 우선 / API 폴백. 실패 시 None."""
    import json as _json
    system = (
        "당신은 한국 건설사 재무분석 전문가입니다. "
        "시공사분석 보고서의 '요약 재무상황' 섹션 말미에 붙일 '최근 동향' 보충 단락을 작성합니다.\n\n"
        "작성 절차:\n"
        "STEP 1. 웹검색 툴로 해당 시공사의 최근 3년간 주요 뉴스를 2~3회 검색합니다. "
        "쿼리는 한국어로 구성하되, 회사명과 함께 '수주', '신용등급', '회사채', '손실', '충당금', 'PF', '우발채무', "
        "'합병', '상장폐지' 등의 키워드를 조합.\n"
        "STEP 2. 다음 카테고리만 선별:\n"
        "  - 대형 수주·계약 체결/해지 (수천억 이상)\n"
        "  - 신용등급 변동, 회사채 발행\n"
        "  - 해외 프로젝트 손실·충당금·대손 설정\n"
        "  - PF 우발채무, 법적 분쟁, 부도·회생 우려\n"
        "  - 지배구조 변화 (합병·편입·상장폐지)\n"
        "STEP 3. 선별된 뉴스를 바탕으로 단락 1개(약 300~500자)를 작성. "
        "제공된 재무 요약 숫자와 뉴스 맥락을 연결해 '최근 동향이 재무구조/외형/수익성에 어떻게 반영되고 있는지'를 서술.\n\n"
        "작성 규칙:\n"
        "- 공시 보고서 톤. '~으로 알려졌습니다', '언론 보도에 따르면~', '~한 것으로 전해집니다' 등 간접 화법 사용.\n"
        "- 출처(언론사명, URL) 인라인 인용 금지.\n"
        "- 회사는 '시공사'로 지칭.\n"
        "- 검색 결과가 없거나 관련성이 낮으면 빈 문자열 반환 (억지 삽입 금지).\n"
        "- 출력은 반드시 JSON 형식: {\"최근동향\": \"...\"}. 다른 텍스트·마크다운 금지."
    )
    ctx_json = _json.dumps(ctx, ensure_ascii=False, indent=2)
    user = f"[재무 요약]\n{ctx_json}\n\n[출력]\n"

    text, news = _llm_invoke(system, user, use_web_search=WEB_SEARCH_ENABLED, max_tokens=2000)
    if text is None:
        return None
    if news:
        _save_news_audit(ctx.get("회사", "unknown"), "section2", news)
    try:
        start = text.find("{")
        end = text.rfind("}")
        if start < 0 or end < 0:
            return None
        parsed = _json.loads(text[start:end + 1])
        s = parsed.get("최근동향", "")
        if isinstance(s, str) and len(s.strip()) >= 50:
            return s.strip()
    except Exception as e:
        print(f"  [LLM 시트2] 파싱 실패: {e}")
    return None


def generate_section2_supplement(company_name, bs_data, is_data, bs_periods, is_periods):
    """시트2 뉴스 기반 보충 단락 (캐시 포함). 실패 시 None."""
    ctx = _build_section2_supplement_context(company_name, bs_data, is_data, bs_periods, is_periods)
    key = _cache_key({"kind": "section2_supplement", "ctx": ctx})
    cpath = _cache_path(company_name, ctx.get("기준시점"), key)
    cached = _cache_load(cpath)
    if cached and "출력" in cached:
        print(f"  [LLM 시트2] 캐시 히트: {os.path.basename(cpath)}")
        return cached["출력"]
    result = _llm_generate_section2_supplement(ctx)
    if result:
        _cache_save(cpath, {"컨텍스트": ctx, "출력": result})
    return result


def generate_section3_narrative(company_name, ratio_data, ratio_periods,
                                 bs_data=None, is_data=None, bs_periods=None, is_periods=None,
                                 business_sections=None):
    """시트3 서술문 (하이브리드: 규칙 팩트 추출 + Claude LLM, 실패 시 규칙 폴백)"""
    context = _build_ratio_context(
        company_name, ratio_data, ratio_periods,
        bs_data=bs_data, is_data=is_data,
        bs_periods=bs_periods, is_periods=is_periods,
        business_sections=business_sections,
    )
    key = _cache_key(context)
    cpath = _cache_path(company_name, context.get("기준시점"), key)
    cached = _cache_load(cpath)
    if cached and "출력" in cached:
        print(f"  [LLM] 캐시 히트: {os.path.basename(cpath)}")
        parsed = cached["출력"]
    else:
        parsed = _llm_generate_section3(context)
        if parsed:
            _cache_save(cpath, {"컨텍스트": context, "출력": parsed})

    if not parsed:
        return _generate_section3_narrative_rulebased(company_name, ratio_data, ratio_periods)

    return [
        f"1) 안정성비율\n\n{parsed['안정성']}",
        f"2) 성장성비율\n\n{parsed['성장성']}",
        f"3) 수익성비율\n\n{parsed['수익성']}",
    ]


# ──────────────────────────────────────────────
# 시트 생성
# ──────────────────────────────────────────────
def apply_cell(ws, row, col, value, font=None, fill=None, alignment=None, number_format=None):
    """셀에 값과 스타일 적용"""
    cell = ws.cell(row=row, column=col, value=value)
    cell.border = THIN_BORDER
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if number_format:
        cell.number_format = number_format
    return cell


def write_summary_financial(wb, company_name, bs_data, is_data, bs_periods, is_periods, business_sections=None):
    """시트2: 시공사 요약 재무상황"""
    ws = wb.create_sheet("2. 시공사 요약 재무상황")

    # 열 너비
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 30
    for c in range(3, 3 + max(len(bs_periods), len(is_periods))):
        ws.column_dimensions[get_column_letter(c)].width = 18

    out_row = 1
    ws.cell(row=out_row, column=2, value="(2) 시공사의 요약 재무상황").font = TITLE_FONT
    out_row += 2

    # ── 요약 재무상태표 ──
    ws.cell(row=out_row, column=2, value=f"요약 재무상태표 – {company_name}").font = SECTION_FONT
    ws.cell(row=out_row, column=3, value="(단위: 백만원)").font = UNIT_FONT
    ws.cell(row=out_row, column=3).alignment = Alignment(horizontal="right")
    out_row += 2

    # 헤더
    apply_cell(ws, out_row, 2, "구 분", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    for i, p in enumerate(bs_periods):
        apply_cell(ws, out_row, 3 + i, period_label(*p), font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
    out_row += 1

    # 데이터 (선택 기간에 데이터가 하나도 없는 행은 제외)
    for label, values in bs_data:
        is_section = label.startswith("[") or label.startswith("(")
        is_total = any(t in label for t in ["총계", "자산총계", "부채총계", "자본총계", "부채및자본", "자본과부채", "부채와자본"])
        is_check = ("검증" in label or "공시 - 하위합계" in label
                    or "자산총계 - (" in label or "부채총계 - (" in label)

        # 섹션 헤더/합계가 아닌 일반 항목 중 모든 기간이 빈 행은 스킵
        if not is_section and not is_total and not is_check:
            has_any = any(values.get(p) is not None for p in bs_periods)
            if not has_any:
                continue
        # 검증 행은 출력 생략
        if is_check:
            continue

        font = SECTION_FONT if (is_section or is_total) else DATA_FONT
        fill = SECTION_FILL if is_section else (TOTAL_FILL if is_total else None)

        apply_cell(ws, out_row, 2, label, font=font, fill=fill)
        for i, p in enumerate(bs_periods):
            val = values.get(p)
            cell_val = to_millions(val) if val is not None else None
            c = apply_cell(ws, out_row, 3 + i, cell_val, font=font, fill=fill,
                          alignment=Alignment(horizontal="right"))
            if isinstance(cell_val, (int, float)):
                c.number_format = "#,##0"
        out_row += 1

    # Source 표시
    latest_label = period_label(*bs_periods[0]) if bs_periods else ""
    out_row += 1
    ws.cell(row=out_row, column=2,
            value=f"(※ Source: DART, {latest_label} 연결기준)").font = Font(size=8, italic=True)
    out_row += 3

    # ── 요약 손익계산서 ──
    ws.cell(row=out_row, column=2, value=f"요약 손익계산서 – {company_name}").font = SECTION_FONT
    ws.cell(row=out_row, column=3, value="(단위: 백만원)").font = UNIT_FONT
    ws.cell(row=out_row, column=3).alignment = Alignment(horizontal="right")
    out_row += 2

    # 헤더
    apply_cell(ws, out_row, 2, "구 분", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    for i, p in enumerate(is_periods):
        apply_cell(ws, out_row, 3 + i, period_label(*p), font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
    out_row += 1

    # 데이터
    for label, values in is_data:
        is_pct = any(t in label for t in ["원가율", "판관비율"])
        font = DATA_FONT
        apply_cell(ws, out_row, 2, label, font=font)
        for i, p in enumerate(is_periods):
            val = values.get(p)
            if is_pct:
                cell_val = val  # 비율은 그대로
                fmt = '0.0"%"' if isinstance(val, (int, float)) else None
            else:
                cell_val = to_millions(val) if isinstance(val, (int, float)) else val
                fmt = "#,##0"
            c = apply_cell(ws, out_row, 3 + i, cell_val, font=font,
                          alignment=Alignment(horizontal="right"))
            if fmt and isinstance(cell_val, (int, float)):
                c.number_format = fmt
        out_row += 1

    out_row += 1
    ws.cell(row=out_row, column=2,
            value=f"(※ Source: DART, {latest_label} 연결기준)").font = Font(size=8, italic=True)

    # 서술문 (기존 규칙 기반 — 절대 변경 안 함)
    narratives = generate_section2_narrative(company_name, bs_data, is_data, bs_periods, is_periods,
                                              business_sections=business_sections)
    out_row += 3
    for text in narratives:
        lines = text.split("\n")
        for line in lines:
            if line.strip():
                ws.cell(row=out_row, column=2, value=line.strip())
                if line.startswith("1)") or line.startswith("2)"):
                    ws.cell(row=out_row, column=2).font = SECTION_FONT
                else:
                    ws.cell(row=out_row, column=2).font = DATA_FONT
                    ws.cell(row=out_row, column=2).alignment = Alignment(wrap_text=True)
                out_row += 1
            else:
                out_row += 1
        out_row += 1

    # 뉴스 기반 보충 단락 (LLM + 웹검색, 실패 시 스킵)
    supplement = generate_section2_supplement(company_name, bs_data, is_data, bs_periods, is_periods)
    if supplement:
        out_row += 1
        ws.cell(row=out_row, column=2, value="3) (참고) 최근 동향").font = SECTION_FONT
        out_row += 2
        ws.cell(row=out_row, column=2, value=supplement).font = DATA_FONT
        ws.cell(row=out_row, column=2).alignment = Alignment(wrap_text=True)
        out_row += 1

    return ws


def write_financial_ratios(wb, company_name, ratio_data, ratio_periods,
                            bs_data=None, is_data=None, bs_periods=None, is_periods=None,
                            business_sections=None):
    """시트3: 시공사의 재무분석"""
    ws = wb.create_sheet("3. 시공사의 재무분석")

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 22
    for c in range(3, 3 + len(ratio_periods)):
        ws.column_dimensions[get_column_letter(c)].width = 16

    out_row = 1
    ws.cell(row=out_row, column=2, value="(3) 시공사의 재무분석").font = TITLE_FONT
    out_row += 2
    ws.cell(row=out_row, column=2, value="시공사의 재무비율은 다음과 같습니다.").font = DATA_FONT
    out_row += 2

    ws.cell(row=out_row, column=2, value=f"주요 재무비율 – {company_name}").font = SECTION_FONT
    ws.cell(row=out_row, column=3, value="(단위: %, 배)").font = UNIT_FONT
    ws.cell(row=out_row, column=3).alignment = Alignment(horizontal="right")
    out_row += 2

    # 헤더
    apply_cell(ws, out_row, 2, "구 분", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    for i, p in enumerate(ratio_periods):
        apply_cell(ws, out_row, 3 + i, period_label(*p), font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
    out_row += 1

    # 데이터
    section_labels = {"안정성비율", "성장성비율", "수익성비율"}
    for label, values in ratio_data:
        is_section = label in section_labels
        font = SECTION_FONT if is_section else DATA_FONT
        fill = SECTION_FILL if is_section else None

        apply_cell(ws, out_row, 2, label, font=font, fill=fill)
        for i, p in enumerate(ratio_periods):
            val = values.get(p)
            c = apply_cell(ws, out_row, 3 + i, val, font=font, fill=fill,
                          alignment=Alignment(horizontal="right"))
            if isinstance(val, (int, float)):
                c.number_format = "0.0"
        out_row += 1

    out_row += 1
    latest_label = period_label(*ratio_periods[0]) if ratio_periods else ""
    ws.cell(row=out_row, column=2,
            value=f"(※ Source: DART 기반 산출, {latest_label} 연결기준)").font = Font(size=8, italic=True)

    # 서술문 (하이브리드: LLM → 규칙 폴백)
    narratives = generate_section3_narrative(
        company_name, ratio_data, ratio_periods,
        bs_data=bs_data, is_data=is_data,
        bs_periods=bs_periods, is_periods=is_periods,
        business_sections=business_sections,
    )
    out_row += 3
    for text in narratives:
        lines = text.split("\n")
        for line in lines:
            if line.strip():
                ws.cell(row=out_row, column=2, value=line.strip())
                if line.strip().startswith(("1)", "2)", "3)")):
                    ws.cell(row=out_row, column=2).font = SECTION_FONT
                else:
                    ws.cell(row=out_row, column=2).font = DATA_FONT
                    ws.cell(row=out_row, column=2).alignment = Alignment(wrap_text=True)
                out_row += 1
            else:
                out_row += 1
        out_row += 1

    return ws


# ──────────────────────────────────────────────
# 시트4: PEER 시공사 비교
# ──────────────────────────────────────────────
_ACTIVE_CORP_CACHE = {}


def _corp_code_has_recent_filings(corp_code, years=3):
    """corp_code의 최근 N년 정기공시 존재 여부. 판단 불가(API 오류) 시 None."""
    import urllib.request
    import urllib.parse
    from datetime import date, timedelta
    try:
        from 사업보고서_파싱 import DART_API_KEY as _key
    except Exception:
        return None
    end = date.today()
    bgn = end - timedelta(days=365 * years)
    params = urllib.parse.urlencode({
        "crtfc_key": _key, "corp_code": corp_code,
        "bgn_de": bgn.strftime("%Y%m%d"), "end_de": end.strftime("%Y%m%d"),
        "pblntf_ty": "A", "page_count": 1,
    })
    url = f"https://opendart.fss.or.kr/api/list.json?{params}"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            d = json.loads(resp.read().decode("utf-8"))
        return d.get("status") == "000"
    except Exception:
        return None


def _pick_active_corp_code(codes):
    """동명 corp_code 후보 중 실제 정기공시 활동이 있는 엔트리 선택.

    DART에 같은 회사명의 stale 엔트리가 복수 존재할 수 있음
    (두산건설 00115852[공시 0건] vs 00102760[정상 공시], 삼성물산 구/현 등).
    MAX 규칙만으로는 stale 쪽 corp_code가 더 클 때 오선택 → 최근 3년
    정기공시가 있는 후보 중 MAX, 전부 판단 불가면 MAX 폴백.
    """
    codes = [c for c in codes if c]
    if not codes:
        return None
    if len(codes) == 1:
        return codes[0]
    key = tuple(sorted(codes))
    if key in _ACTIVE_CORP_CACHE:
        return _ACTIVE_CORP_CACHE[key]
    active = [c for c in codes if _corp_code_has_recent_filings(c)]
    picked = max(active) if active else max(codes)
    _ACTIVE_CORP_CACHE[key] = picked
    return picked


# 영문 약어 ↔ 한글 표기 변환 테이블 (전 모듈 공용 — 세 매칭 로직 통합)
# 긴/복합 패턴을 앞에 배치 (예: HDC가 HD보다 먼저 치환되어야 함)
ENG_KOR_ALIASES = [
    # 복합/특수 (긴 패턴 우선)
    ("D&amp;I한라", "디앤아이한라"), ("D&I한라", "디앤아이한라"),
    ("D&amp;I", "디앤아이"), ("D&I", "디앤아이"),
    ("HDC", "에이치디씨"), ("KCC", "케이씨씨"),
    # 단일
    ("DL", "디엘"), ("SK", "에스케이"), ("LG", "엘지"),
    ("KT", "케이티"), ("GS", "지에스"), ("LS", "엘에스"),
    ("CJ", "씨제이"), ("HD", "에이치디"), ("HL", "에이치엘"),
]


def _find_corp_info_by_name(name):
    """corpcode_cache.xml에서 회사명 → (corp_code, corp_name) 조회.
    상장·정확매칭 우선, 없으면 부분매칭, 없으면 영한약어 치환 후 재시도.
    반환: (corp_code, corp_name) or (None, None)."""
    import xml.etree.ElementTree as ET
    cache = os.path.join(SCRIPT_DIR, "corpcode_cache.xml")
    if not os.path.exists(cache):
        return (None, None)
    try:
        tree = ET.parse(cache)
    except Exception:
        return (None, None)

    # 영한 약어 치환 (공용 테이블)
    alias_rules = ENG_KOR_ALIASES

    def _apply_alias(s):
        """영한 치환 모든 변형 생성 (단방향 각각)."""
        out = {s}
        for eng, kor in alias_rules:
            if eng in s:
                out.add(s.replace(eng, kor))
            if kor in s:
                out.add(s.replace(kor, eng))
        return out

    def _candidates(n):
        cands = set()
        base = {n, n.strip()}
        # 괄호/주식회사 제거
        clean = n.replace("(주)", "").replace("㈜", "").replace("주식회사", "").replace(" ", "").strip()
        base.add(clean)
        # 모든 기본 후보에 영한 치환 적용
        for b in list(base):
            cands.update(_apply_alias(b))
        return [c for c in cands if c]

    candidates = _candidates(name)
    # 정규화 함수 (비교용)
    def _norm(s):
        return s.replace("(주)", "").replace("㈜", "").replace("주식회사", "").replace(" ", "").strip()

    norm_cands = [(_norm(c), c) for c in candidates]

    exact_listed_l = []
    exact_any_l = []
    partial_listed = (None, None)
    partial_any = (None, None)

    for item in tree.getroot().findall("list"):
        n = item.findtext("corp_name", "")
        c = item.findtext("corp_code", "")
        s = item.findtext("stock_code", "").strip()
        if not n or not c:
            continue
        n_norm = _norm(n)
        for nc, _raw in norm_cands:
            if not nc:
                continue
            if n_norm == nc:
                # 동명 stale 엔트리 대비: 정확매칭은 전부 수집 후 활성 검증
                if s:
                    exact_listed_l.append((c, n))
                exact_any_l.append((c, n))
                break
            elif nc in n_norm or n_norm in nc:
                if s and not partial_listed[0]:
                    partial_listed = (c, n)
                elif not partial_any[0]:
                    partial_any = (c, n)
                break
    for tier in (exact_listed_l, exact_any_l):
        if tier:
            code = _pick_active_corp_code([c for c, _ in tier])
            for c, n in tier:
                if c == code:
                    return (c, n)
            return tier[0]
    for r in (partial_listed, partial_any):
        if r[0]:
            return r
    return (None, None)


def _find_corp_code_by_name(name):
    """하위 호환: corp_code만 반환."""
    code, _ = _find_corp_info_by_name(name)
    return code


def _load_shigong_corp_cache():
    if os.path.exists(SHIGONG_CORP_CACHE):
        try:
            import json as _json
            with open(SHIGONG_CORP_CACHE, "r", encoding="utf-8") as f:
                return _json.load(f)
        except Exception:
            return {}
    return {}


def _save_shigong_corp_cache(data):
    import json as _json
    os.makedirs(os.path.dirname(SHIGONG_CORP_CACHE), exist_ok=True)
    try:
        with open(SHIGONG_CORP_CACHE, "w", encoding="utf-8") as f:
            _json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [시평 corp 캐시 저장 실패] {e}")


def load_shigong_rankings():
    """'25년도 종합건설사업자 시공능력평가결과(누리집).xlsx' 토건 시트 로드.
    return: [(rank, raw_name, 시평액, 공사실적, 경영평가액), ...]."""
    if not os.path.exists(SHIGONG_FILE):
        return []
    try:
        wb = load_workbook(SHIGONG_FILE, data_only=True)
    except Exception as e:
        print(f"  [시공능력평가 파일 로드 실패] {e}")
        return []
    if "토건" not in wb.sheetnames:
        return []
    ws = wb["토건"]
    rows = []
    for r in range(6, ws.max_row + 1):
        rank = ws.cell(row=r, column=1).value
        name = ws.cell(row=r, column=2).value
        cap = ws.cell(row=r, column=7).value   # 시공능력평가액(토건)
        perf = ws.cell(row=r, column=8).value  # 공사실적평가액
        mgmt = ws.cell(row=r, column=9).value  # 경영평가액
        if rank and name:
            try:
                rows.append((int(rank), str(name).strip(), cap, perf, mgmt))
            except (ValueError, TypeError):
                continue
    wb.close()
    rows.sort(key=lambda x: x[0])
    return rows


def load_shigong_all_sheets():
    """시공능력평가 엑셀의 5개 시트(토건/토목/건축/산설/조경)에서 회사별 데이터 수집.
    return: {sheet_name: [(rank, name, 시평액, 공사실적, 경영, 기술, 신인도, 등록번호, 소재지), ...]}"""
    SHEET_NAMES = ["토건", "토목", "건축", "산설", "조경"]
    result = {}
    if not os.path.exists(SHIGONG_FILE):
        return result
    try:
        wb = load_workbook(SHIGONG_FILE, data_only=True)
    except Exception:
        return result
    for sn in SHEET_NAMES:
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]
        rows = []
        for r in range(6, ws.max_row + 1):
            rank = ws.cell(row=r, column=1).value
            name = ws.cell(row=r, column=2).value
            if not rank or not name:
                continue
            try:
                rows.append({
                    "rank": int(rank),
                    "name": str(name).strip(),
                    "city": str(ws.cell(row=r, column=4).value or "").strip(),
                    "reg_no": str(ws.cell(row=r, column=6).value or "").strip(),
                    "total": ws.cell(row=r, column=7).value,     # 시공능력평가액
                    "perf": ws.cell(row=r, column=8).value,      # 공사실적평가액
                    "mgmt": ws.cell(row=r, column=9).value,      # 경영평가액
                    "tech": ws.cell(row=r, column=10).value,     # 기술능력평가액
                    "trust": ws.cell(row=r, column=11).value,    # 신인도평가액
                })
            except (ValueError, TypeError):
                continue
        rows.sort(key=lambda x: x["rank"])
        result[sn] = rows
    wb.close()
    return result


def find_company_in_shigong_sheets(company_name, all_sheets, corp_code=None, corp_cache=None):
    """5개 시트에서 대상 회사의 엔트리 검색.
    매칭 우선순위: 정규화 정확 일치 → 부분(substring) 일치.
    부분 일치 후보가 여럿이면 순위(rank)순 첫 매칭이 아닌, 이름이 가장 긴(=가장 구체적인)
    엔트리를 선택한다.
    return: {sheet_name: entry_dict} (토건은 rank 포함)"""

    def _norm(s):
        s = re.sub(r"\(주\)|㈜|주식회사|\s+", "", s)
        return s

    def _expand_abbr(s):
        """영문 약어를 한글로 변환한 후보 생성 (공용 테이블, 긴 패턴 우선)"""
        result = s
        for eng, kor in ENG_KOR_ALIASES:
            result = result.replace(eng, kor)
        return result

    # corp_code가 있으면 corp_cache를 활용하여 정식명칭으로 검색
    target_names = {company_name}
    if corp_cache:
        for _rk, info in corp_cache.items():
            if info.get("corp_code") == corp_code and info.get("name"):
                target_names.add(info["name"])
    # 영한 변환 후보도 추가
    expanded = set()
    for tn in target_names:
        exp = _expand_abbr(tn)
        if exp != tn:
            expanded.add(exp)
    target_names.update(expanded)

    norm_targets = [t for t in (_norm(tn) for tn in target_names) if t]

    found = {}
    for sn, rows in all_sheets.items():
        exact_hit = None
        sub_hits = []
        for entry in rows:
            en = _norm(entry["name"])
            for tn_n in norm_targets:
                if en == tn_n:
                    exact_hit = entry
                    break
                if tn_n in en or en in tn_n:
                    sub_hits.append(entry)
                    break
            if exact_hit:
                break
        if exact_hit:
            found[sn] = exact_hit
        elif sub_hits:
            # 부분 일치가 여럿이면 이름이 가장 긴(가장 구체적인) 엔트리 우선
            found[sn] = max(sub_hits, key=lambda e: len(_norm(e["name"])))
    return found


# ──────────────────────────────────────────────
# CAK 대한건설협회 시공능력평가 API (보조 데이터 소스)
# ──────────────────────────────────────────────
CAK_EVAL_CACHE = os.path.join(SCRIPT_DIR, ".cache", "cak_eval")

def fetch_cak_evaluation(company_name):
    """대한건설협회 웹사이트에서 시공능력 평가액 상세 조회.
    return: {"hwno", "sangho", "gongsiInfo": {a10,b10,c10,d10,e10,...}, "dateList": [...]}
    실패 시 None."""
    # 캐시 확인 (파일명 금지 문자 치환 — 신용등급 캐시와 동일 규칙)
    os.makedirs(CAK_EVAL_CACHE, exist_ok=True)
    safe_name = re.sub(r'[\\/*?:"<>|]', "_", str(company_name))
    cache_file = os.path.join(CAK_EVAL_CACHE, f"{safe_name}.json")
    if os.path.exists(cache_file):
        try:
            with open(cache_file, "r", encoding="utf-8") as f:
                cached = json.load(f)
            # 캐시 유효: 7일
            import time
            if time.time() - os.path.getmtime(cache_file) < 7 * 86400:
                return cached
        except Exception:
            pass

    try:
        import requests
    except ImportError:
        print("    [CAK] requests 설치 중...")
        os.system(f"{sys.executable} -m pip install requests")
        import requests

    BASE = "https://www.cak.or.kr"
    session = requests.Session()
    ua = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"

    try:
        # Step 1: CSRF 토큰 + 세션 쿠키
        r1 = session.get(f"{BASE}/lay1/program/S1T56C252/biz/bizSearch.do",
                         headers={"User-Agent": ua}, timeout=15)
        csrf_match = re.search(r'name="_csrf"\s+content="([^"]+)"', r1.text)
        if not csrf_match:
            print("    [CAK] CSRF 토큰 추출 실패")
            return None
        csrf = csrf_match.group(1)
        headers = {"X-CSRF-TOKEN": csrf, "User-Agent": ua,
                   "Referer": f"{BASE}/lay1/program/S1T56C252/biz/bizSearch.do"}

        # Step 2: 회사 검색 → hwno
        r2 = session.post(f"{BASE}/biz/ajax/srchBizList.do",
                          data={"srh_sangho": company_name, "srh_sort": "sigong",
                                "srh_sort_dir": "DESC", "cpage": 1,
                                "pageUnit": 20, "firstIndex": 1},
                          headers=headers, timeout=15)
        data2 = r2.json()
        biz_list = data2.get("bizList", [])
        if not biz_list:
            print(f"    [CAK] '{company_name}' 검색 결과 없음")
            return None

        # 정확 매칭 우선 (상호에서 ㈜/주식회사/괄호/공백 제거 후 비교)
        # 주의: 문자 클래스가 아닌 문자열 치환 사용 — [㈜주식회사]는 개별 문자를
        # 지워버려 '주','식','회','사' 포함 상호를 훼손함
        def _norm_cak(s):
            s = str(s or "")
            for token in ("(주)", "㈜", "주식회사"):
                s = s.replace(token, "")
            return re.sub(r"[\s()]", "", s)
        target_norm = _norm_cak(company_name)
        best = None
        for b in biz_list:
            if _norm_cak(b.get("sangho2", "")) == target_norm or _norm_cak(b.get("sangho", "")) == target_norm:
                best = b
                break
        if best is None and len(target_norm) >= 3:
            # 부분 일치 fallback (한쪽이 다른쪽을 포함, 양쪽 3자 이상)
            for b in biz_list:
                for key in ("sangho2", "sangho"):
                    bn = _norm_cak(b.get(key, ""))
                    if len(bn) >= 3 and (target_norm in bn or bn in target_norm):
                        best = b
                        break
                if best is not None:
                    break
        if best is None:
            print(f"    [CAK] '{company_name}' 정규화 매칭 실패 (검색 결과 {len(biz_list)}건 중 일치 없음) — 스킵")
            return None

        hwno = best["hwno"]
        sangho = best.get("sangho", company_name)

        # Step 3: 상세 데이터
        headers["Referer"] = f"{BASE}/lay1/program/S1T56C252/biz/bizSearchView.do"
        r3 = session.post(f"{BASE}/biz/ajax/bizSearchDetailView.do",
                          data={"hwno": hwno},
                          headers=headers, timeout=15)
        data3 = r3.json()
        gi = data3.get("gongsiInfo", {})
        date_list = data3.get("dateList", [])

        result = {
            "hwno": hwno,
            "sangho": sangho,
            "gongsiInfo": gi,
            "dateList": date_list,
        }

        # 캐시 저장
        with open(cache_file, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)

        return result

    except Exception as e:
        print(f"    [CAK] API 호출 실패: {e}")
        return None


# ──────────────────────────────────────────────
# 시트8: 시공능력
# ──────────────────────────────────────────────
# 업종 코드 suffix → 시트명 매핑
_LICENSE_MAP = [
    ("10", "토건", "토목건축공사업"),
    ("20", "토목", "토목공사업"),
    ("40", "건축", "건축공사업"),
    ("50", "산설", "산업·환경설비공사업"),
    ("64", "조경", "조경공사업"),
]

def _build_cak_license_table(cak_data):
    """CAK API gongsiInfo에서 업종별 평가액 추출.
    return: [{"license": str, "reg_no": str, "total": int, "perf": int, "mgmt": int, "tech": int, "trust": int}, ...]"""
    gi = cak_data.get("gongsiInfo", {}) if cak_data else {}
    if not gi:
        return []
    rows = []
    for suffix, _sn, label in _LICENSE_MAP:
        total = gi.get(f"e{suffix}")
        if not total:
            continue
        def _safe_int(v):
            if v is None:
                return None
            try:
                return int(str(v).replace(",", ""))
            except (ValueError, TypeError):
                return None
        reg_no_raw = gi.get(f"regno{suffix}", "")
        rows.append({
            "license": label,
            "reg_no": str(reg_no_raw).strip() if reg_no_raw else "",
            "total": _safe_int(total),
            "perf": _safe_int(gi.get(f"a{suffix}")),
            "mgmt": _safe_int(gi.get(f"b{suffix}")),
            "tech": _safe_int(gi.get(f"c{suffix}")),
            "trust": _safe_int(gi.get(f"d{suffix}")),
        })
    return rows


def _build_excel_license_table(company_entries):
    """엑셀 5시트에서 추출한 회사 데이터로 업종별 평가액 구성.
    company_entries: {sheet_name: entry_dict}"""
    SHEET_LICENSE = {
        "토건": "토목건축공사업",
        "토목": "토목공사업",
        "건축": "건축공사업",
        "산설": "산업·환경설비공사업",
        "조경": "조경공사업",
    }
    rows = []
    for sn in ["토건", "토목", "건축", "산설", "조경"]:
        entry = company_entries.get(sn)
        if not entry:
            continue
        total = entry.get("total")
        if not total:
            continue
        reg_no = entry.get("reg_no", "")
        rows.append({
            "license": SHEET_LICENSE[sn],
            "reg_no": reg_no,
            "total": total,
            "perf": entry.get("perf"),
            "mgmt": entry.get("mgmt"),
            "tech": entry.get("tech"),
            "trust": entry.get("trust"),
        })
    return rows


def _generate_sheet8_narrative(company_name, target_rank, license_table):
    """시트8 서술문 생성 — 규칙 기반."""
    if not target_rank:
        return f"시공사의 시공능력 평가 관련 정보를 확인할 수 없습니다."

    # 토건 시평액
    togeon_total = None
    for lt in license_table:
        if lt["license"] == "토목건축공사업":
            togeon_total = lt.get("total")
            break

    parts = []
    parts.append(f"시공사는 국내 종합건설업체 중 2025년 시공능력평가액 기준 {target_rank}위에 위치하고 있습니다.")
    if togeon_total:
        parts.append(f"토목건축 시공능력평가액은 {togeon_total:,}백만원입니다.")

    n_license = len(license_table)
    if n_license > 1:
        license_names = [lt["license"] for lt in license_table]
        parts.append(f"토목건축공사업 외 {', '.join(license_names[1:])} 등 총 {n_license}개 업종에 등록되어 있습니다.")

    return " ".join(parts)


# ──────────────────────────────────────────────
# 시트6: 차입금 및 사채 내역
# ──────────────────────────────────────────────
def _is_llm_borrowings(bb_data):
    """LLM 파서 결과인지 (스키마: short_term_borrowings/...) 확인."""
    if not isinstance(bb_data, dict):
        return False
    keys = set(bb_data.keys())
    return any(k in keys for k in
               ("short_term_borrowings", "long_term_borrowings", "summary_table",
                "maturity_breakdown", "report_style"))


def _write_sheet6_section_title(ws, row, text, unit_text="(단위: 백만원, %)"):
    apply_cell(ws, row, 2, text, font=SECTION_FONT)
    apply_cell(ws, row, 5, unit_text, font=UNIT_FONT,
               alignment=Alignment(horizontal="right"))


def _filter_real_items(items):
    """amount 0 또는 None 항목 제거 — DART raw에 미사용 row가 섞임."""
    return [it for it in (items or [])
            if it.get("amount") not in (None, 0)]


def _write_borrowings_table_detailed(ws, start_row, title, items, subtotal,
                                      deductions, total, kind="단기"):
    """상세형 차입금 표 (구분 | 차입처 | 이자율 | 금액).
    kind='단기' / '장기' / '사채'."""
    out_row = start_row
    _write_sheet6_section_title(ws, out_row, title)
    out_row += 2

    # 헤더
    if kind == "사채":
        headers = [(2, "종류"), (3, "발행일/만기일"), (4, "이자율(%)"), (5, "금액")]
    else:
        headers = [(2, "구분"), (3, "차입처"), (4, "이자율(%)"), (5, "금액")]
    for col, hdr in headers:
        apply_cell(ws, out_row, col, hdr, font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
    out_row += 1

    items = _filter_real_items(items)
    for it in items:
        if kind == "사채":
            apply_cell(ws, out_row, 2, it.get("name", ""), font=DATA_FONT)
            issue = it.get("issue_date") or ""
            mat = it.get("maturity") or ""
            if issue and mat:
                date_label = f"{issue} ~ {mat}"
            elif mat:
                date_label = mat
            elif issue:
                date_label = issue
            else:
                date_label = "-"
            apply_cell(ws, out_row, 3, date_label, font=DATA_FONT,
                       alignment=Alignment(horizontal="center"))
        else:
            apply_cell(ws, out_row, 2, it.get("name", ""), font=DATA_FONT)
            lender_text = it.get("lender", "") or ""
            refs = it.get("footnote_refs") or []
            if refs:
                lender_text = f"{lender_text} ({','.join(refs)})".strip()
            apply_cell(ws, out_row, 3, lender_text, font=DATA_FONT)
        rate = it.get("rate")
        apply_cell(ws, out_row, 4, rate if rate else "-", font=DATA_FONT,
                   alignment=Alignment(horizontal="center"))
        c = apply_cell(ws, out_row, 5, it.get("amount", 0), font=DATA_FONT,
                       alignment=Alignment(horizontal="right"))
        c.number_format = "#,##0"
        out_row += 1

    # 소계
    if subtotal is not None and (deductions or total != subtotal):
        apply_cell(ws, out_row, 2, "소계", font=Font(bold=True, size=10))
        for col in (3, 4):
            apply_cell(ws, out_row, col, None)
        c = apply_cell(ws, out_row, 5, subtotal, font=Font(bold=True, size=10),
                       alignment=Alignment(horizontal="right"))
        c.number_format = "#,##0"
        out_row += 1

    # 차감 항목
    for d in (deductions or []):
        apply_cell(ws, out_row, 2, f"차감: {d.get('label', '')}", font=DATA_FONT)
        for col in (3, 4):
            apply_cell(ws, out_row, col, None)
        c = apply_cell(ws, out_row, 5, d.get("amount", 0), font=DATA_FONT,
                       alignment=Alignment(horizontal="right"))
        c.number_format = "#,##0;(#,##0)"
        out_row += 1

    # 합계
    if total is not None:
        label = f"{kind} 합계" if kind in ("단기", "장기", "사채") else "합계"
        apply_cell(ws, out_row, 2, label, font=Font(bold=True, size=10), fill=TOTAL_FILL)
        for col in (3, 4):
            apply_cell(ws, out_row, col, None, fill=TOTAL_FILL)
        c = apply_cell(ws, out_row, 5, total, font=Font(bold=True, size=10), fill=TOTAL_FILL,
                       alignment=Alignment(horizontal="right"))
        c.number_format = "#,##0"
        out_row += 1

    return out_row


def _write_borrowings_table_summary(ws, start_row, summary_table):
    """요약형 금융상품부채 표 (그룹 | 항목 | 금액)."""
    out_row = start_row
    _write_sheet6_section_title(ws, out_row, "장·단기차입금 내역", "(단위: 백만원)")
    out_row += 2

    for col, hdr in [(2, "구분"), (3, "항목"), (5, "금액")]:
        apply_cell(ws, out_row, col, hdr, font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
    out_row += 1

    for g in (summary_table.get("groups") or []):
        group_name = g.get("group", "")
        items = g.get("items") or []
        for i, it in enumerate(items):
            apply_cell(ws, out_row, 2, group_name if i == 0 else "", font=DATA_FONT)
            apply_cell(ws, out_row, 3, it.get("label", ""), font=DATA_FONT)
            c = apply_cell(ws, out_row, 5, it.get("amount", 0), font=DATA_FONT,
                           alignment=Alignment(horizontal="right"))
            c.number_format = "#,##0"
            out_row += 1
        sub = g.get("subtotal")
        if sub is not None:
            apply_cell(ws, out_row, 2, "소계", font=Font(bold=True, size=10))
            apply_cell(ws, out_row, 3, None)
            c = apply_cell(ws, out_row, 5, sub, font=Font(bold=True, size=10),
                           alignment=Alignment(horizontal="right"))
            c.number_format = "#,##0"
            out_row += 1

    total = summary_table.get("total")
    if total is not None:
        apply_cell(ws, out_row, 2, "합계", font=Font(bold=True, size=10), fill=TOTAL_FILL)
        for col in (3,):
            apply_cell(ws, out_row, col, None, fill=TOTAL_FILL)
        c = apply_cell(ws, out_row, 5, total, font=Font(bold=True, size=10), fill=TOTAL_FILL,
                       alignment=Alignment(horizontal="right"))
        c.number_format = "#,##0"
        out_row += 1

    return out_row


def _write_maturity_breakdown(ws, start_row, mb):
    """잔존계약 만기별 구분 표."""
    out_row = start_row
    _write_sheet6_section_title(ws, out_row, "차입금 및 리스부채의 잔존계약 만기별 구분",
                                  "(단위: 백만원)")
    out_row += 2

    columns = mb.get("columns") or []
    # 헤더
    apply_cell(ws, out_row, 2, "구분", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    for ci, col_name in enumerate(columns):
        col_idx = 3 + ci
        if col_idx > 12:
            break
        apply_cell(ws, out_row, col_idx, col_name, font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
    out_row += 1

    # 차입금/리스부채 row만 출력 (자산/매입채무 등은 제외)
    INCLUDE_LABELS = ("차입금", "사채", "리스부채")
    rows = mb.get("rows") or []
    for r in rows:
        label = (r.get("label") or "").strip()
        if not any(kw in label for kw in INCLUDE_LABELS):
            continue
        if "매입" in label or "지급채무" in label or "기타채권" in label:
            continue
        apply_cell(ws, out_row, 2, label, font=DATA_FONT)
        for ci, val in enumerate((r.get("values") or [])[:len(columns)]):
            col_idx = 3 + ci
            if col_idx > 12:
                break
            if val is None or val == "-":
                apply_cell(ws, out_row, col_idx, "-", font=DATA_FONT,
                           alignment=Alignment(horizontal="right"))
            else:
                c = apply_cell(ws, out_row, col_idx, val, font=DATA_FONT,
                               alignment=Alignment(horizontal="right"))
                c.number_format = "#,##0"
        out_row += 1
    return out_row


def _write_footnotes(ws, start_row, footnotes):
    """주석 텍스트 (담보, 변동금리 등)."""
    out_row = start_row
    for fn in footnotes or []:
        ref = fn.get("ref", "")
        text = fn.get("text", "")
        line = f"({ref}) {text}" if ref else text
        c = apply_cell(ws, out_row, 2, line,
                       font=Font(size=9, color="555555"),
                       alignment=Alignment(wrap_text=True, vertical="top"))
        ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row, end_column=12)
        out_row += 1
    return out_row


def write_sheet6_borrowings_bonds(wb, company_name, bb_data, chosen_period, raw_meta=None):
    """시트6: 차입금 및 사채 내역.
    LLM 파서 스키마(detailed/summary 자동 분기) + regex fallback 모두 처리.

    raw_meta (옵션): {"bond_section": {"title", "size"}} — bonds 빈 케이스 안내용.
    예: 금호건설처럼 사채 잔액 0(만기상환)으로 LLM이 bonds=None 반환하면
        raw에 사채 섹션이 있는지 확인하여 "당기 잔액 없음" 메모 출력.
    """
    ws = wb.create_sheet("6. 차입금 및 사채 내역")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 18
    for ch in range(6, 13):
        ws.column_dimensions[get_column_letter(ch)].width = 14

    out_row = 1
    apply_cell(ws, out_row, 2, "(6) 차입금 및 사채 내역", font=TITLE_FONT)
    out_row += 2

    year, quarter = chosen_period
    period_str = f"{year}년 {quarter}"

    if not bb_data:
        apply_cell(ws, out_row, 2,
                   "[데이터 없음 — 사업보고서 주석에서 차입금/사채 정보 미확인]",
                   font=Font(color="999999", italic=True))
        return ws

    # ── LLM 스키마 ──
    if _is_llm_borrowings(bb_data):
        scope = bb_data.get("scope", "연결")
        unit = bb_data.get("unit", "백만원")
        style = bb_data.get("report_style", "detailed")
        st = bb_data.get("short_term_borrowings") or {}
        lt = bb_data.get("long_term_borrowings") or {}
        bd = bb_data.get("bonds") or {}
        summary = bb_data.get("summary_table")
        mb = bb_data.get("maturity_breakdown")
        footnotes = bb_data.get("footnotes") or []

        intro = f"{period_str} 현재 시공사의 장·단기차입금 및 사채의 내역은 다음과 같습니다."
        apply_cell(ws, out_row, 2, intro, font=DATA_FONT,
                   alignment=Alignment(wrap_text=True))
        ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row, end_column=12)
        out_row += 2

        # LLM 출력 자동 검증 실패 시 경고 표기 (수치 재확인 필요)
        validation_warning = bb_data.get("_validation_warning")
        if validation_warning:
            apply_cell(ws, out_row, 2,
                       f"⚠ [자동 검증 경고] {validation_warning} — 아래 수치는 원문(DART)과 대조 확인이 필요합니다.",
                       font=Font(color="CC0000", bold=True, size=10),
                       alignment=Alignment(wrap_text=True))
            ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row, end_column=12)
            out_row += 2

        # detailed: 단기 + 장기 + 사채 3표
        has_detail = bool((st.get("items") or [])) or bool((lt.get("items") or [])) or bool((bd.get("items") or []))
        if has_detail:
            if st.get("items"):
                out_row = _write_borrowings_table_detailed(
                    ws, out_row, "단기차입금 내역",
                    st.get("items"), st.get("subtotal"),
                    st.get("deductions"), st.get("total"), kind="단기")
                apply_cell(ws, out_row, 2,
                           f"(※ Source: DART, {period_str} {scope}기준)",
                           font=Font(size=9, italic=True, color="666666"))
                out_row += 2

            if lt.get("items"):
                out_row = _write_borrowings_table_detailed(
                    ws, out_row, "장기차입금 내역",
                    lt.get("items"), lt.get("subtotal"),
                    lt.get("deductions"), lt.get("total"), kind="장기")
                apply_cell(ws, out_row, 2,
                           f"(※ Source: DART, {period_str} {scope}기준)",
                           font=Font(size=9, italic=True, color="666666"))
                out_row += 2

            if bd.get("items"):
                out_row = _write_borrowings_table_detailed(
                    ws, out_row, "사채 내역",
                    bd.get("items"), bd.get("subtotal"),
                    bd.get("deductions"), bd.get("total"), kind="사채")
                apply_cell(ws, out_row, 2,
                           f"(※ Source: DART, {period_str} {scope}기준)",
                           font=Font(size=9, italic=True, color="666666"))
                out_row += 2
            else:
                # bonds 빈 케이스 — raw에 사채 섹션 있으면 안내 메모
                bond_meta = (raw_meta or {}).get("bond_section")
                if bond_meta:
                    _write_sheet6_section_title(ws, out_row, "사채 내역")
                    out_row += 2
                    apply_cell(ws, out_row, 2,
                               "※ 당기 사채 잔액 없음 (사업보고서 본문에 사채 항목 존재하나 잔액 0 또는 만기상환).",
                               font=Font(color="666666", italic=True))
                    ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row, end_column=10)
                    out_row += 2

        # summary 표 (대우건설/DL건설 형)
        if summary and summary.get("groups"):
            out_row = _write_borrowings_table_summary(ws, out_row, summary)
            apply_cell(ws, out_row, 2,
                       f"(※ Source: DART, {period_str} {scope}기준)",
                       font=Font(size=9, italic=True, color="666666"))
            out_row += 2

        # 만기 분석
        if mb and mb.get("rows"):
            out_row = _write_maturity_breakdown(ws, out_row, mb)
            apply_cell(ws, out_row, 2,
                       f"(※ Source: DART, {period_str} {scope}기준)",
                       font=Font(size=9, italic=True, color="666666"))
            out_row += 2

        # 주석 (담보/변동금리 등)
        if footnotes:
            apply_cell(ws, out_row, 2, "주석", font=SECTION_FONT)
            out_row += 1
            out_row = _write_footnotes(ws, out_row, footnotes)

        return ws

    # ── regex fallback 스키마 (구) ──
    apply_cell(ws, out_row, 2,
               f"{period_str} 현재 시공사의 장·단기차입금 및 사채의 내역은 다음과 같습니다.",
               font=DATA_FONT, alignment=Alignment(wrap_text=True))
    ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row, end_column=12)
    out_row += 2

    borrowings = bb_data.get("borrowings", {})
    bonds = bb_data.get("bonds", {})
    source = bb_data.get("source", "연결")

    br_items = borrowings.get("items", [])
    bond_items_all = bonds.get("items", [])

    # ── thin-regex fallback: 디엘건설처럼 raw가 빈약해 BS rollup만 잡힌 경우 ──
    # 모든 item이 lender 비고 rate None → rollup-only로 간주, 단일 summary 표로 렌더
    all_items = br_items + bond_items_all
    if all_items and all(
        not (it.get("lender") or "").strip() and not it.get("rate")
        for it in all_items
    ):
        short_si = [{"label": it.get("name") or "단기차입금", "amount": it.get("amount", 0)}
                    for it in br_items if it.get("category") == "단기"]
        long_si = [{"label": it.get("name") or "장기차입금", "amount": it.get("amount", 0)}
                   for it in br_items if it.get("category") == "장기"]
        # 사채는 bonds.items 또는 borrowings.items의 category="사채"에 들어있을 수 있음
        bond_si = [{"label": it.get("name") or "사채", "amount": it.get("amount", 0)}
                   for it in br_items if it.get("category") == "사채"]
        bond_si += [{"label": it.get("name") or "사채", "amount": it.get("amount", 0)}
                    for it in bond_items_all]
        groups = []
        if short_si:
            groups.append({
                "group": "단기 금융상품부채",
                "items": short_si,
                "subtotal": sum(x["amount"] for x in short_si),
            })
        if long_si or bond_si:
            items = long_si + bond_si
            groups.append({
                "group": "장기 금융상품부채",
                "items": items,
                "subtotal": sum(x["amount"] for x in items),
            })
        summary = {
            "groups": groups,
            "total": sum(g["subtotal"] for g in groups),
        }
        out_row = _write_borrowings_table_summary(ws, out_row, summary)
        apply_cell(ws, out_row, 2, f"(※ Source: DART, {period_str} {source}기준)",
                   font=Font(size=9, italic=True, color="666666"))
        return ws

    if br_items:
        # 단기/장기 분리
        short_items = [it for it in br_items if it.get("category") == "단기"]
        long_items = [it for it in br_items if it.get("category") == "장기"]
        sub = borrowings.get("subtotals", {})
        if short_items:
            out_row = _write_borrowings_table_detailed(
                ws, out_row, "단기차입금 내역",
                short_items, None, None,
                sub.get("short_term_total"), kind="단기")
            apply_cell(ws, out_row, 2, f"(※ Source: DART, {period_str} {source}기준)",
                       font=Font(size=9, italic=True, color="666666"))
            out_row += 2
        if long_items:
            deductions = []
            if sub.get("pv_discount"):
                deductions.append({"label": "현재가치할인차금", "amount": sub["pv_discount"]})
            if sub.get("current_portion_lt"):
                deductions.append({"label": "유동성장기부채", "amount": sub["current_portion_lt"]})
            out_row = _write_borrowings_table_detailed(
                ws, out_row, "장기차입금 내역",
                long_items, None, deductions,
                sub.get("long_term_total"), kind="장기")
            apply_cell(ws, out_row, 2, f"(※ Source: DART, {period_str} {source}기준)",
                       font=Font(size=9, italic=True, color="666666"))
            out_row += 2

    bond_items = bonds.get("items", [])
    if bond_items:
        bst = bonds.get("subtotals", {})
        deductions = []
        if bst.get("discount"):
            deductions.append({"label": "사채할인발행차금", "amount": bst["discount"]})
        if bst.get("current_portion"):
            deductions.append({"label": "1년이내만기도래분", "amount": bst["current_portion"]})
        out_row = _write_borrowings_table_detailed(
            ws, out_row, "사채 내역",
            bond_items, bst.get("subtotal"), deductions,
            bst.get("total"), kind="사채")
        apply_cell(ws, out_row, 2, f"(※ Source: DART, {period_str} {source}기준)",
                   font=Font(size=9, italic=True, color="666666"))

    return ws


# ──────────────────────────────────────────────
# 시트7 PF 우발부채 — 출력
# ──────────────────────────────────────────────
def _fmt_cell_value(v):
    """LLM rows 배열의 셀 값 정규화 — None/빈문자열은 '-'."""
    if v is None or v == "":
        return "-"
    return v


def _is_numeric(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _write_sheet7_table(ws, start_row, title, columns, rows, total_row=None,
                          unit_text="(단위: 백만원)", footnote=None,
                          source_text=None):
    """시트7 일반 표 렌더링 (헤더 + 본문 rows + total_row + footnote)."""
    out_row = start_row
    apply_cell(ws, out_row, 2, title, font=SECTION_FONT)
    n_cols = len(columns) if columns else 0
    if n_cols > 0:
        last_col = min(2 + n_cols, 12)
        apply_cell(ws, out_row, last_col, unit_text, font=UNIT_FONT,
                   alignment=Alignment(horizontal="right"))
    out_row += 1

    # 헤더
    if columns:
        for ci, col_name in enumerate(columns):
            col_idx = 2 + ci
            if col_idx > 12:
                break
            apply_cell(ws, out_row, col_idx, col_name,
                       font=HEADER_FONT, fill=HEADER_FILL,
                       alignment=Alignment(horizontal="center", wrap_text=True))
        out_row += 1

    # 본문
    for r in (rows or []):
        if not isinstance(r, list):
            continue
        for ci, val in enumerate(r):
            col_idx = 2 + ci
            if col_idx > 12:
                break
            v = _fmt_cell_value(val)
            if _is_numeric(v):
                c = apply_cell(ws, out_row, col_idx, v, font=DATA_FONT,
                               alignment=Alignment(horizontal="right"))
                c.number_format = "#,##0"
            else:
                apply_cell(ws, out_row, col_idx, v, font=DATA_FONT,
                           alignment=Alignment(wrap_text=True))
        out_row += 1

    # total_row
    if total_row and isinstance(total_row, list):
        for ci, val in enumerate(total_row):
            col_idx = 2 + ci
            if col_idx > 12:
                break
            v = _fmt_cell_value(val)
            if _is_numeric(v):
                c = apply_cell(ws, out_row, col_idx, v,
                               font=Font(bold=True, size=10), fill=TOTAL_FILL,
                               alignment=Alignment(horizontal="right"))
                c.number_format = "#,##0"
            else:
                apply_cell(ws, out_row, col_idx, v,
                           font=Font(bold=True, size=10), fill=TOTAL_FILL,
                           alignment=Alignment(horizontal="center", wrap_text=True))
        out_row += 1

    # 출처
    if source_text:
        apply_cell(ws, out_row, 2, source_text,
                   font=Font(size=9, italic=True, color="666666"))
        out_row += 1

    # footnote
    if footnote:
        apply_cell(ws, out_row, 2, footnote,
                   font=Font(size=9, color="555555"),
                   alignment=Alignment(wrap_text=True, vertical="top"))
        ws.merge_cells(start_row=out_row, start_column=2,
                       end_row=out_row, end_column=12)
        out_row += 1

    return out_row + 1  # 다음 표와 한 줄 공백


def _write_sheet7_summary_status(ws, start_row, summary, source_text=None):
    """우발채무 현황 표 (label | amount). is_subtotal 행은 강조."""
    out_row = start_row
    title = summary.get("title") or "우발채무 현황"
    apply_cell(ws, out_row, 2, title, font=SECTION_FONT)
    apply_cell(ws, out_row, 5, "(단위: 백만원)", font=UNIT_FONT,
               alignment=Alignment(horizontal="right"))
    out_row += 1

    # 헤더
    apply_cell(ws, out_row, 2, "구분", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    apply_cell(ws, out_row, 5, "금액", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    out_row += 1

    for r in (summary.get("rows") or []):
        if not isinstance(r, dict):
            continue
        label = r.get("label", "")
        amt = r.get("amount")
        is_sub = bool(r.get("is_subtotal"))
        font = Font(bold=True, size=10) if is_sub else DATA_FONT
        fill = TOTAL_FILL if is_sub else None
        apply_cell(ws, out_row, 2, label, font=font, fill=fill)
        if _is_numeric(amt):
            c = apply_cell(ws, out_row, 5, amt, font=font, fill=fill,
                           alignment=Alignment(horizontal="right"))
            c.number_format = "#,##0"
        else:
            apply_cell(ws, out_row, 5, _fmt_cell_value(amt), font=font, fill=fill,
                       alignment=Alignment(horizontal="right"))
        out_row += 1

    if source_text:
        apply_cell(ws, out_row, 2, source_text,
                   font=Font(size=9, italic=True, color="666666"))
        out_row += 1

    fn = summary.get("footnote")
    if fn:
        apply_cell(ws, out_row, 2, fn,
                   font=Font(size=9, color="555555"),
                   alignment=Alignment(wrap_text=True, vertical="top"))
        ws.merge_cells(start_row=out_row, start_column=2,
                       end_row=out_row, end_column=12)
        out_row += 1
    return out_row + 1


def _generate_section7_narrative(data, period_str):
    """시트7 서술문 — 규칙 기반 1문단."""
    if not data:
        return None
    summary = data.get("summary_status") or {}
    rows = summary.get("rows") or []
    if not rows:
        return None

    # 합계/총계 행 찾기
    total_row = None
    pf_total_row = None
    for r in rows:
        lbl = (r.get("label") or "").replace(" ", "")
        if "총계" in lbl or "총 계" in (r.get("label") or ""):
            total_row = r
        if "PF관련" in lbl and "합계" in lbl:
            pf_total_row = r

    bits = []
    if pf_total_row and _is_numeric(pf_total_row.get("amount")):
        amt = pf_total_row["amount"]
        bits.append(f"{period_str} 기준 시공사는 PF와 관련하여 보증금액 기준 약 {_fmt_eok(amt)}의 신용보강을 제공하고 있습니다.")

    # 책임준공 / SOC / 수분양자
    extras = []
    for r in rows:
        lbl = (r.get("label") or "").replace(" ", "")
        amt = r.get("amount")
        if not _is_numeric(amt):
            continue
        if "책임준공" in lbl:
            extras.append(f"책임준공 미이행시 조건부 채무인수 {_fmt_eok(amt)}")
        elif "SOC" in lbl:
            extras.append(f"SOC 보증 {_fmt_eok(amt)}")
        elif "수분양자" in lbl:
            extras.append(f"수분양자 중도금대출 보증 {_fmt_eok(amt)}")
    if extras:
        bits.append("이 외 " + ", ".join(extras) + "을 보유하고 있습니다.")

    if total_row and _is_numeric(total_row.get("amount")):
        bits.append(f"우발채무 총계는 {_fmt_eok(total_row['amount'])}입니다.")

    return " ".join(bits) if bits else None


def _fmt_eok(amt_million):
    """백만원 → '○조 ○,○○○억원' 형식."""
    if not _is_numeric(amt_million):
        return "-"
    eok = amt_million / 100.0  # 백만원 → 억원
    if abs(eok) >= 10000:
        jo = int(eok // 10000)
        rem = eok - jo * 10000
        return f"{jo}조 {rem:,.0f}억원"
    return f"{eok:,.0f}억원"


def write_sheet7_contingencies(wb, company_name, cont_data, chosen_period):
    """시트7: PF 우발부채 — 5종 표 + 서술문."""
    ws = wb.create_sheet("7. PF 우발부채")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 14
    for ch in range(7, 13):
        ws.column_dimensions[get_column_letter(ch)].width = 14

    out_row = 1
    apply_cell(ws, out_row, 2, "(7) PF 우발부채", font=TITLE_FONT)
    out_row += 2

    year, quarter = chosen_period
    period_str = f"{year}년 {quarter}"

    if not cont_data:
        apply_cell(ws, out_row, 2,
                   "[데이터 없음 — 사업보고서 본문에서 PF 우발부채 정보 미확인]",
                   font=Font(color="999999", italic=True))
        return ws

    scope = cont_data.get("scope") or "연결"
    as_of = cont_data.get("as_of_period") or period_str
    source_text = f"(※ Source: DART, {as_of}, {scope}기준)"

    # 서술문 (intro)
    narrative = _generate_section7_narrative(cont_data, period_str) \
                or cont_data.get("intro_text")
    if narrative:
        apply_cell(ws, out_row, 2, narrative, font=DATA_FONT,
                   alignment=Alignment(wrap_text=True))
        ws.merge_cells(start_row=out_row, start_column=2,
                       end_row=out_row, end_column=12)
        ws.row_dimensions[out_row].height = 45
        out_row += 2

    # 1) 우발채무 현황
    summary = cont_data.get("summary_status")
    if summary and summary.get("rows"):
        out_row = _write_sheet7_summary_status(ws, out_row, summary,
                                                source_text=source_text)

    # 2) 부동산 PF 세부내역 - 정비사업
    redev = cont_data.get("pf_details_redev")
    if redev and redev.get("rows"):
        out_row = _write_sheet7_table(
            ws, out_row,
            redev.get("title") or "부동산 PF 세부내역 - 정비사업",
            redev.get("columns") or [],
            redev.get("rows") or [],
            total_row=redev.get("total_row"),
            footnote=redev.get("footnote"),
            source_text=source_text)

    # 3) 부동산 PF 세부내역 - 기타사업
    other = cont_data.get("pf_details_other")
    if other and other.get("rows"):
        out_row = _write_sheet7_table(
            ws, out_row,
            other.get("title") or "부동산 PF 세부내역 - 기타사업",
            other.get("columns") or [],
            other.get("rows") or [],
            total_row=other.get("total_row"),
            footnote=other.get("footnote"),
            source_text=source_text)

    # 4) PF 우발부채 요약표
    pf_summary = cont_data.get("pf_summary_table")
    if pf_summary and pf_summary.get("rows"):
        out_row = _write_sheet7_table(
            ws, out_row,
            pf_summary.get("title") or "PF우발부채 요약표",
            pf_summary.get("columns") or [],
            pf_summary.get("rows") or [],
            total_row=pf_summary.get("total_row"),
            footnote=pf_summary.get("footnote"),
            source_text=source_text)

    # 5) 책임준공 약정내역
    rc = cont_data.get("responsibility_completion")
    if rc and rc.get("rows"):
        out_row = _write_sheet7_table(
            ws, out_row,
            rc.get("title") or "부동산 PF 책임준공 약정내역",
            rc.get("columns") or [],
            rc.get("rows") or [],
            total_row=rc.get("total_row"),
            footnote=rc.get("footnote"),
            source_text=source_text)

    # 6) 지급보증 4종 표 (제공한/제공받은/특수관계자 제공/특수관계자 담보)
    for key, default_title in [
        ("guarantees_provided", "제공한 지급보증 내역"),
        ("guarantees_received", "제공받은 지급보증 내역"),
        ("related_party_guarantees", "특수관계자에 대한 지급보증 약정"),
        ("related_party_collateral", "특수관계자에 대한 담보제공자산"),
    ]:
        g = cont_data.get(key)
        if g and isinstance(g, dict) and g.get("rows"):
            out_row = _write_sheet7_table(
                ws, out_row,
                g.get("title") or default_title,
                g.get("columns") or [],
                g.get("rows") or [],
                total_row=g.get("total_row"),
                footnote=g.get("footnote"),
                source_text=source_text)

    # 7) 추가 표 (SOC, 수분양자 중도금 등)
    for ext in (cont_data.get("extra_tables") or []):
        if not isinstance(ext, dict) or not ext.get("rows"):
            continue
        out_row = _write_sheet7_table(
            ws, out_row,
            ext.get("title") or "기타 표",
            ext.get("columns") or [],
            ext.get("rows") or [],
            total_row=ext.get("total_row"),
            footnote=ext.get("footnote"),
            source_text=source_text)

    return ws


def write_sheet8_construction_capability(wb, company_name, corp_code=None):
    """시트8: 시공능력 — 표1(순위)+표2(업종별 평가액)+서술문."""
    ws = wb.create_sheet("8. 시공능력")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 30
    for c in range(3, 9):
        ws.column_dimensions[get_column_letter(c)].width = 18

    # ── 데이터 수집 ──
    # 1) 엑셀에서 전체 시트 로드
    all_sheets = load_shigong_all_sheets()
    togeon_list = all_sheets.get("토건", [])

    # 2) 대상 회사 찾기 (토건 시트 기준)
    corp_cache = {}
    if os.path.exists(SHIGONG_CORP_CACHE):
        try:
            with open(SHIGONG_CORP_CACHE, "r", encoding="utf-8") as f:
                corp_cache = json.load(f)
        except Exception:
            pass

    target_rank = None
    if corp_code:
        shigong_compat = [(e["rank"], e["name"], e["total"], e["perf"], e["mgmt"])
                          for e in togeon_list]
        target_rank = find_shigong_entry_by_corp(corp_code, shigong_compat, corp_cache)

    # 3) 5개 시트에서 대상 회사 업종별 데이터 수집
    company_entries = find_company_in_shigong_sheets(
        company_name, all_sheets, corp_code, corp_cache)

    # corp_code 기반 순위 실패 시 이름 매칭으로 fallback
    if not target_rank and company_entries.get("토건"):
        target_rank = company_entries["토건"].get("rank")

    # 4) CAK API로 업종별 상세 (엑셀에 없는 등록번호 보강 + fallback)
    # CAK 검색명: 엑셀 정식 상호명 우선 (영문 약어 → 정식명 변환)
    cak_search_names = [company_name]
    togeon_entry = company_entries.get("토건")
    if togeon_entry and togeon_entry.get("name"):
        # 정식 상호에서 (주), ㈜, 주식회사 제거
        formal = re.sub(r"\(주\)|㈜|주식회사", "", togeon_entry["name"]).strip()
        formal = re.sub(r"^\s+|\s+$", "", formal)
        if formal and formal != company_name:
            cak_search_names.insert(0, formal)

    cak_data = None
    license_table = _build_excel_license_table(company_entries)

    def _try_cak(names):
        for nm in names:
            result = fetch_cak_evaluation(nm)
            if result:
                return result
        return None

    if not license_table:
        # 엑셀에 없으면 CAK API 시도
        print(f"    엑셀에서 {company_name} 업종별 데이터 없음 → CAK API 시도...")
        cak_data = _try_cak(cak_search_names)
        license_table = _build_cak_license_table(cak_data)
    else:
        # 등록번호 보강: CAK API에서 등록번호가 더 정확
        cak_data = _try_cak(cak_search_names)
        if cak_data:
            cak_lt = _build_cak_license_table(cak_data)
            cak_reg = {lt["license"]: lt["reg_no"] for lt in cak_lt if lt.get("reg_no")}
            for lt in license_table:
                if not lt.get("reg_no") or lt["reg_no"].strip() in ("", "0"):
                    lt["reg_no"] = cak_reg.get(lt["license"], "")
                elif lt["license"] in cak_reg:
                    lt["reg_no"] = cak_reg[lt["license"]]

    # ── 시트 작성 ──
    out_row = 1
    ws.cell(row=out_row, column=2, value="(8) 시공능력").font = TITLE_FONT
    out_row += 2

    # 서술문
    narrative = _generate_sheet8_narrative(company_name, target_rank, license_table)
    ws.cell(row=out_row, column=2, value=narrative).font = DATA_FONT
    ws.cell(row=out_row, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    # 서술문 병합 (B~G)
    ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row, end_column=7)
    out_row += 2

    # ═══════════════════════════════════════
    # 표1: 시공능력 평가 순위 (상위 N위, 대상 포함)
    # ═══════════════════════════════════════
    if togeon_list and target_rank:
        # 순위 범위: 1위부터 대상 순위까지 (최소 10위)
        max_rank = max(target_rank, 10)
        display_rows = [e for e in togeon_list if e["rank"] <= max_rank]

        ws.cell(row=out_row, column=2,
                value=f"2025년 시공능력 평가 순위 – {company_name}").font = SECTION_FONT
        ws.cell(row=out_row, column=3, value="(단위: 백만원)").font = UNIT_FONT
        ws.cell(row=out_row, column=3).alignment = Alignment(horizontal="right")
        out_row += 2

        # 헤더
        headers = ["No.", "회사명", "토건 시평액", "지역"]
        cols = [2, 3, 4, 5]
        for ci, (col, hdr) in enumerate(zip(cols, headers)):
            apply_cell(ws, out_row, col, hdr, font=HEADER_FONT, fill=HEADER_FILL,
                       alignment=Alignment(horizontal="center"))
        out_row += 1

        # 데이터
        # 하이라이트 색상 (대상 회사)
        HIGHLIGHT_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        for entry in display_rows:
            is_target = (entry["rank"] == target_rank)
            fill = HIGHLIGHT_FILL if is_target else None
            apply_cell(ws, out_row, 2, entry["rank"], font=DATA_FONT, fill=fill,
                       alignment=Alignment(horizontal="center"))
            apply_cell(ws, out_row, 3, entry["name"], font=DATA_FONT, fill=fill)
            c = apply_cell(ws, out_row, 4, entry["total"], font=DATA_FONT, fill=fill,
                          alignment=Alignment(horizontal="right"))
            if entry["total"]:
                c.number_format = "#,##0"
            apply_cell(ws, out_row, 5, entry["city"], font=DATA_FONT, fill=fill,
                       alignment=Alignment(horizontal="center"))
            out_row += 1

        # 출처
        ws.cell(row=out_row, column=2,
                value="(※ Source: 대한건설협회 홈페이지)").font = Font(size=9, italic=True, color="666666")
        out_row += 1
        ws.cell(row=out_row, column=2,
                value="(주1) 동 공시내용은 2025년 7월 31일 국내건설공사 수주를 기준으로 적용되었습니다."
                ).font = Font(size=9, italic=True, color="666666")
        out_row += 2

    # ═══════════════════════════════════════
    # 표2: 시공능력 평가액 상세 (업종별)
    # ═══════════════════════════════════════
    if license_table:
        ws.cell(row=out_row, column=2,
                value=f"2025년 시공능력 평가액 – {company_name}").font = SECTION_FONT
        ws.cell(row=out_row, column=3, value="(단위: 백만원)").font = UNIT_FONT
        ws.cell(row=out_row, column=3).alignment = Alignment(horizontal="right")
        out_row += 2

        # 헤더 (2행 병합)
        apply_cell(ws, out_row, 2, "업종 및 등록번호", font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
        ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row + 1, end_column=2)
        apply_cell(ws, out_row, 3, "2025년도", font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
        sub_headers = ["공사실적평가액", "경영평가액", "기술능력평가액", "신인도평가액"]
        for ci, sh in enumerate(sub_headers):
            apply_cell(ws, out_row, 4 + ci, sh, font=HEADER_FONT, fill=HEADER_FILL,
                       alignment=Alignment(horizontal="center"))
        out_row += 1
        apply_cell(ws, out_row, 3, "시공능력평가액", font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
        # sub_headers 아래는 이미 위 행에서 표시
        out_row += 1

        # 데이터
        for lt in license_table:
            label = lt["license"]
            if lt.get("reg_no") and lt["reg_no"].strip() not in ("", "0"):
                label += f" 제 {lt['reg_no'].strip()}호"
            apply_cell(ws, out_row, 2, label, font=DATA_FONT)
            for ci, key in enumerate(["total", "perf", "mgmt", "tech", "trust"]):
                val = lt.get(key)
                if val is None or val == 0:
                    c = apply_cell(ws, out_row, 3 + ci, "-", font=DATA_FONT,
                                  alignment=Alignment(horizontal="right"))
                else:
                    c = apply_cell(ws, out_row, 3 + ci, val, font=DATA_FONT,
                                  alignment=Alignment(horizontal="right"))
                    c.number_format = "#,##0"
            out_row += 1

        # 출처
        ws.cell(row=out_row, column=2,
                value="(※ Source: 대한건설협회 홈페이지)").font = Font(size=9, italic=True, color="666666")
        out_row += 1

    elif not togeon_list:
        ws.cell(row=out_row, column=2,
                value="[시공능력평가 데이터 없음]").font = Font(color="999999", italic=True)

    return ws


def find_shigong_entry_by_corp(target_corp_code, shigong_list, corp_cache):
    """target_corp_code와 일치하는 시공능력평가 엔트리 찾기.
    캐시에 있으면 즉시 반환, 없으면 시평 엔트리를 순회하며 corp_code 조회.
    최대 탐색 범위: 1~200위 (건설 대기업은 대부분 상위권)"""
    # 1) 캐시에서 corp_code → rank 역조회
    for rank_str, info in corp_cache.items():
        if info.get("corp_code") == target_corp_code:
            return int(rank_str)

    # 2) 시평 엔트리 순회 (상위 200위 우선)
    max_probe = 200
    for i, (rank, name, _, _, _) in enumerate(shigong_list[:max_probe]):
        rank_str = str(rank)
        if rank_str in corp_cache:
            continue  # 이미 조회됨
        cc = _find_corp_code_by_name(name)
        # corp_code=None인 엔트리는 캐시에 저장하지 않음 (다음 실행에서 재시도 가능하도록)
        if cc:
            corp_cache[rank_str] = {"name": name, "corp_code": cc}
        if cc == target_corp_code:
            _save_shigong_corp_cache(corp_cache)
            return rank
    _save_shigong_corp_cache(corp_cache)
    return None


def get_peer_ranks(target_rank, total_count, count=4):
    """±2위 원칙으로 peer 순위 4개 선정. 경계(1위, 끝) 케이스는 반대쪽으로 확장."""
    if target_rank is None or total_count <= 1:
        return []
    ideal = [target_rank - 2, target_rank - 1, target_rank + 1, target_rank + 2]
    valid = [r for r in ideal if 1 <= r <= total_count and r != target_rank]
    if len(valid) >= count:
        return valid[:count]
    # 부족분 보충: 더 먼 순위로 확장
    need = count - len(valid)
    extra = []
    step = 3
    while need > 0 and step <= 50:
        for delta in (-step, step):
            r = target_rank + delta
            if 1 <= r <= total_count and r != target_rank and r not in valid and r not in extra:
                extra.append(r)
                need -= 1
                if need == 0:
                    break
        step += 1
    return sorted(set(valid + extra))


def ensure_peer_financial_file(peer_name, peer_corp_code=None, peer_official_name=None,
                               timeout_sec=300, target_period=None):
    """재무데이터 폴더에서 peer 파일 검색. 없으면 재무데이터_엑셀변환.py 자동 실행.
    매칭 기준: peer_corp_code가 있으면 파일명→corp_code 조회로 비교, 없으면 이름 부분매칭.
    subprocess 호출 시에는 peer_official_name(DART 공식명) 우선 사용 → 영한 표기 차이 해결.
    target_period가 주어지면 기존 파일에 해당 기간 데이터가 있는지 검사 —
    없으면(오래된 파일) 재생성을 시도한다.
    return: 파일 경로 또는 None."""
    import subprocess
    os.makedirs(INPUT_DIR, exist_ok=True)

    # 1) 폴더 내 corp_code 기반 검색 (가장 정확)
    def _find_in_folder():
        if peer_corp_code:
            for f in os.listdir(INPUT_DIR):
                if not f.endswith(".xlsx") or f.startswith("~$"):
                    continue
                file_company = f.split("_재무데이터")[0]
                fc = _find_corp_code_by_name(file_company)
                if fc == peer_corp_code:
                    return os.path.join(INPUT_DIR, f)
        # 이름 부분매칭 fallback
        peer_clean = peer_name.replace("(주)", "").replace("㈜", "").replace("주식회사", "").replace(" ", "").strip()
        for f in os.listdir(INPUT_DIR):
            if not f.endswith(".xlsx") or f.startswith("~$"):
                continue
            file_company = f.split("_재무데이터")[0].replace(" ", "")
            if peer_clean and (peer_clean in file_company or file_company in peer_clean):
                return os.path.join(INPUT_DIR, f)
        return None

    def _file_has_period(path, period):
        """기존 파일에 period 데이터 컬럼이 있는지 검사."""
        try:
            wb = load_workbook(path, data_only=True)
            ws_bs2 = wb["재무상태표"] if "재무상태표" in wb.sheetnames else None
            ws_is2 = wb["손익계산서"] if "손익계산서" in wb.sheetnames else None
            if ws_bs2 is None:
                wb.close()
                return False
            cmap = build_period_col_map(ws_is2) if ws_is2 else None
            avail = detect_periods(ws_bs2, cmap)
            wb.close()
            return period in avail
        except Exception as e:
            print(f"    [peer 파일 검사 실패] {os.path.basename(path)}: {e}")
            return False

    existing = _find_in_folder()
    if existing:
        if target_period is None or _file_has_period(existing, target_period):
            return existing
        print(f"    [peer 재무데이터] 기존 파일에 {period_label(*target_period)} 데이터 없음 → 재생성 시도")

    # 2) 자동 생성 — subprocess 호출 시 DART 공식명 우선 사용
    subprocess_name = peer_official_name or peer_name
    # subprocess_name에 괄호 등이 있으면 그대로 넘김 (find_corp_code가 처리)
    print(f"  [peer 재무데이터 자동 생성] {subprocess_name}")

    # 실패 시 부분 생성 파일 정리를 위해 사전 파일 목록 스냅샷
    files_before = set(os.listdir(INPUT_DIR))

    def _cleanup_partial_outputs():
        """subprocess 실패/타임아웃 시 새로 생긴 xlsx(부분 생성 가능성) 삭제."""
        try:
            for f in os.listdir(INPUT_DIR):
                if f.endswith(".xlsx") and not f.startswith("~$") and f not in files_before:
                    try:
                        os.remove(os.path.join(INPUT_DIR, f))
                        print(f"    [정리] 부분 생성 파일 삭제: {f}")
                    except OSError:
                        pass
        except Exception:
            pass

    try:
        proc = subprocess.run(
            [sys.executable, FINANCIAL_CONVERTER, subprocess_name],
            input="1\n",
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=timeout_sec,
        )
        tail = "\n".join((proc.stdout or "").splitlines()[-6:])
        if tail:
            print("    " + tail.replace("\n", "\n    "))
        if proc.returncode != 0:
            err_tail = (proc.stderr or "")[-300:]
            print(f"    [생성 실패 rc={proc.returncode}] {err_tail}")
            _cleanup_partial_outputs()
            return existing  # 재생성 실패 — 기존 파일이라도 있으면 사용 (없으면 None)
    except subprocess.TimeoutExpired:
        print(f"    [타임아웃] {subprocess_name} 생성 시간 초과")
        _cleanup_partial_outputs()
        return existing
    except Exception as e:
        print(f"    [예외] {e}")
        _cleanup_partial_outputs()
        return existing

    # 생성 후 재검색
    return _find_in_folder() or existing


def _get_strict(data_list, label_keyword, period, skip_subtotals=True):
    """소계·합계 행을 스킵하는 엄격 버전 _get.
    - '(' 로 시작하는 라벨(소계) 스킵
    - '합계' 포함 라벨 스킵
    - 그 외에는 키워드 포함 첫 매칭 반환.
    """
    for label, values in data_list:
        raw = str(label).strip()
        if skip_subtotals:
            if raw.startswith("(") or "합계" in raw:
                continue
        clean = raw.replace("ㆍ", "").replace("[", "").replace("]", "").replace(" ", "").strip()
        if label_keyword.replace(" ", "") in clean:
            v = values.get(period)
            if isinstance(v, (int, float)):
                return v
    return None


def extract_peer_snapshot(filepath, target_period):
    """peer 재무데이터 파일에서 시트4용 수치 추출.
    target_period가 있으면 해당 기간, 없으면 최신(4Q 우선) 사용.
    return: {지표명: 값} 또는 None.

    순차입부채는 '차입금의존도 × 자산총계' 역산 방식으로 총차입금을 구하고,
    현금및현금성자산 + 단기금융상품을 차감해 계산한다. 이는 BS 라벨 통합·분리
    차이(단기차입금 및 사채 vs 단기차입금 등)를 회피하기 위한 안정적 방법."""
    try:
        wb = load_workbook(filepath, data_only=True)
    except Exception as e:
        print(f"    [로드 실패] {filepath}: {e}")
        return None

    if "재무상태표" not in wb.sheetnames:
        wb.close()
        return None

    ws_bs = wb["재무상태표"]
    ws_is = wb["손익계산서"] if "손익계산서" in wb.sheetnames else None
    ws_ratio = wb["재무비율"] if "재무비율" in wb.sheetnames else None

    # 파일 헤더 기반 컬럼↔기간 맵 (IS 헤더 기준, 날짜 drift 면역)
    col_map = build_period_col_map(ws_is) if ws_is else None

    # 사용할 기간 결정
    available = detect_periods(ws_bs, col_map)
    if not available:
        wb.close()
        return None
    use_period = None
    if target_period and target_period in available:
        use_period = target_period
    else:
        use_period = available[0]
        if target_period and target_period[1] == "4Q":
            same_yr_4q = (target_period[0], "4Q")
            if same_yr_4q in available:
                use_period = same_yr_4q
            else:
                for p in available:
                    if p[1] == "4Q":
                        use_period = p
                        break

    bs_data = read_sheet_data(ws_bs, {use_period}, col_map)
    is_data = read_sheet_data(ws_is, {use_period}, col_map) if ws_is else []
    if ws_is and use_period[1] != "4Q":
        is_data = accumulate_is_data(ws_is, is_data, [use_period], col_map)
    ratio_data = read_sheet_data(ws_ratio, {use_period}, col_map) if ws_ratio else []

    def _bs(kw):
        return _get_strict(bs_data, kw, use_period)

    def _is_(kw):
        return _get_strict(is_data, kw, use_period)

    def _r(kw):
        return _get_strict(ratio_data, kw, use_period)

    snap = {
        "_period": use_period,
        "매출액": _is_("매출액"),
        "영업이익": _is_("영업이익"),
        "유동자산": _bs("유동자산"),
        "현금및현금성자산": _bs("현금및현금성자산"),
        "유동부채": _bs("유동부채"),
        "자산총계": _bs("자산총계"),
        "부채총계": _bs("부채총계"),
        "자본총계": _bs("자본총계"),
        "자본금": _bs("자본금"),
        "단기금융상품": _bs("단기금융상품"),
        "부채비율": _r("부채비율"),
        "유동비율": _r("유동비율"),
        "이자보상배율": _r("이자보상배율"),
        "차입금의존도": _r("차입금의존도"),
    }

    # 단기차입금 및 유동성장기부채 — 전체 통합 라벨 우선, 없으면
    # 단기차입 계열 + 유동성장기 계열 각각 첫 매칭 라벨을 찾아 합산
    # (라벨 변형: 단기차입금및사채 / 유동성장기부채·유동성장기채무·유동성장기차입금및사채 등)
    st_combined = _bs("단기차입금및유동성장기부채")
    if not isinstance(st_combined, (int, float)):
        st = None
        for kw in ("단기차입금및사채", "단기차입금"):
            v = _bs(kw)
            if isinstance(v, (int, float)):
                st = v
                break
        lt_curr = None
        for kw in ("유동성장기차입금및사채", "유동성장기차입금", "유동성장기부채", "유동성장기채무"):
            v = _bs(kw)
            if isinstance(v, (int, float)):
                lt_curr = v
                break
        parts = [x for x in [st, lt_curr] if isinstance(x, (int, float))]
        st_combined = sum(parts) if parts else None
    snap["단기차입금및유동성장기부채"] = st_combined

    # 총차입금 역산: 차입금의존도 × 자산총계
    total_debt = None
    if isinstance(snap["차입금의존도"], (int, float)) and isinstance(snap["자산총계"], (int, float)):
        total_debt = snap["차입금의존도"] / 100.0 * snap["자산총계"]
    snap["총차입금"] = total_debt

    # 순차입부채 = 총차입금 - (현금및현금성자산 + 단기금융상품)
    cash = snap.get("현금및현금성자산") or 0
    sti = snap.get("단기금융상품") or 0
    cash_total = cash + sti if (isinstance(cash, (int, float)) and isinstance(sti, (int, float))) else None
    if isinstance(total_debt, (int, float)) and isinstance(cash_total, (int, float)):
        snap["순차입부채"] = total_debt - cash_total
    else:
        snap["순차입부채"] = None

    # 순차입비율 = 순차입부채 / 자본총계 × 100 (음수면 n/a)
    nd = snap.get("순차입부채")
    eq = snap.get("자본총계")
    if isinstance(nd, (int, float)) and isinstance(eq, (int, float)) and eq > 0 and nd > 0:
        snap["순차입비율"] = round(nd / eq * 100, 1)
    else:
        snap["순차입비율"] = None

    wb.close()
    return snap


CREDIT_RATING_CACHE_DIR = os.path.join(SCRIPT_DIR, ".cache", "credit_rating")


def _credit_rating_cache_path(company_name):
    """신용등급 캐시 경로 — 회사명 + ISO 주차 (매주 자연 갱신)."""
    week_key = _current_week_key()
    safe = re.sub(r'[\\/*?:"<>|]', "_", str(company_name))
    return os.path.join(CREDIT_RATING_CACHE_DIR, f"{safe}_{week_key}.json")


def _llm_fetch_one_credit_rating(company):
    """단일 회사의 최신 회사채 신용등급 조회 (CLI 웹검색).
    캐시 히트 시 즉시 반환. 실패 시 'n/a'."""
    import json as _json
    cache_path = _credit_rating_cache_path(company)
    if os.path.exists(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                return (_json.load(f).get("rating") or "n/a")
        except Exception:
            pass

    system = (
        "당신은 한국 건설사 회사채 신용등급 조회 보조입니다. "
        "웹검색 툴을 사용해 한국 신용평가사(한국기업평가/한국신용평가/NICE신용평가)의 "
        "최신 회사채 등급을 찾아 보고합니다. "
        "출력은 반드시 JSON: {\"rating\": \"<등급> (YYYY.MM)\"} 또는 등급 없으면 {\"rating\": \"n/a\"}. "
        "예: {\"rating\": \"A (2025.06)\"}, {\"rating\": \"AA- (2025.09)\"}. "
        "다른 텍스트·마크다운 금지. JSON만 출력."
    )
    user = (
        f"회사명: {company}\n"
        f"이 회사의 최신 회사채 신용등급을 한국기업평가/한국신용평가/NICE신용평가 중 어느 곳의 평가든 "
        f"가장 최근 평가일 기준으로 1개만 보고하세요. "
        f"등급이 없거나 비상장사면 \"n/a\"."
    )

    # 단일 회사이므로 timeout 짧게 (CLI 기동 ~10s + 웹검색 1-3회)
    text, news, err = _llm_call_claude_cli(
        system, user, use_web_search=True, timeout_sec=240)
    if not text:
        print(f"    [신용등급:{company}] 실패 — {err or 'no text'}")
        return "n/a"

    rating = "n/a"
    try:
        start = text.find("{")
        end = text.rfind("}")
        if start >= 0 and end > start:
            parsed = _json.loads(text[start:end + 1])
            r = parsed.get("rating")
            if isinstance(r, str) and r.strip():
                cand = r.strip()
                if cand.lower() in ("n/a", "na", "없음", "-"):
                    rating = "n/a"
                elif re.match(r"^(AAA|AA|A|BBB|BB|B|CCC|CC|C|D)[+-]?(\s*\(\d{4}\.\d{1,2}\))?$", cand):
                    rating = cand
                else:
                    # LLM이 등급 체계 밖 문자열 반환 (설명문/할루시네이션) → 신뢰 불가
                    print(f"    [신용등급:{company}] 등급 형식 불일치 → 확인불가: {cand!r}")
                    rating = "확인불가"
    except Exception as e:
        print(f"    [신용등급:{company}] 파싱 실패: {e}")
        rating = "n/a"

    # 캐시 저장 (실패/확인불가는 캐싱하지 않음 → 다음 실행에서 재조회)
    if rating not in ("n/a", "확인불가"):
        os.makedirs(CREDIT_RATING_CACHE_DIR, exist_ok=True)
        try:
            with open(cache_path, "w", encoding="utf-8") as f:
                _json.dump({"rating": rating, "company": company}, f, ensure_ascii=False)
        except Exception:
            pass
    return rating


def _llm_fetch_credit_ratings(companies):
    """대상+peer 회사들의 최신 회사채 등급을 회사별 1건씩 직렬 조회.
    회사별 캐시 사용 (.cache/credit_rating/{회사}_{YYYY-WNN}.json, 주 1회 갱신).
    부분 실패 허용 — 한 회사 실패해도 나머지 진행. 반환: {회사명: 등급 or 'n/a'}."""
    if not companies:
        return {}
    result = {}
    for c in companies:
        cache_path = _credit_rating_cache_path(c)
        if os.path.exists(cache_path):
            print(f"    [신용등급:{c}] 캐시 사용")
        else:
            print(f"    [신용등급:{c}] 조회 중...")
        result[c] = _llm_fetch_one_credit_rating(c)
    n_ok = sum(1 for v in result.values() if v != "n/a")
    print(f"  [LLM 신용등급] {n_ok}/{len(companies)} 확보")
    return result


def _build_section4_context(target_name, target_rank, target_snap,
                              peer_names, peer_ranks, peer_snaps, ratings):
    """섹션4 LLM 서술문 컨텍스트."""
    def _fmt(v):
        if isinstance(v, (int, float)):
            return round(v, 1)
        return None
    companies = [target_name] + list(peer_names)
    ranks = [target_rank] + list(peer_ranks)
    snaps = [target_snap] + list(peer_snaps)
    entries = {}
    for name, rank, snap in zip(companies, ranks, snaps):
        if not snap:
            entries[name] = {"순위": rank, "등급": ratings.get(name, "n/a"), "재무": None}
            continue
        entries[name] = {
            "순위": rank,
            "등급": ratings.get(name, "n/a"),
            "부채비율_pct": _fmt(snap.get("부채비율")),
            "유동비율_pct": _fmt(snap.get("유동비율")),
            "이자보상배율_배": _fmt(snap.get("이자보상배율")),
            "순차입비율_pct": _fmt(snap.get("순차입비율")),
        }
    return {
        "대상시공사": target_name,
        "기준시점": period_label(*target_snap["_period"]) if target_snap and target_snap.get("_period") else "",
        "회사별": entries,
    }


def _llm_generate_section4(context):
    """시트4 서술문 LLM 생성 (웹검색 X). CLI 우선 / API 폴백. 실패 시 None."""
    import json as _json
    system = (
        "당신은 한국 건설사 재무분석 전문가입니다. "
        "시공사분석 보고서의 'PEER 시공사 주요 재무지표 비교' 섹션 서술문을 작성합니다.\n\n"
        "작성 규칙:\n"
        "1) 한 문단으로 작성 (약 350~550자). 서술형, 불릿 금지.\n"
        "2) 문체: '~확인됩니다', '~판단됩니다', '~으로 평가됩니다' 등 공시 보고서 톤.\n"
        "3) 대상 시공사는 '시공사'로 지칭, peer는 이름 그대로 사용(약칭 허용).\n"
        "4) 다음 4개 지표를 반드시 비교: 부채비율, 유동비율, 이자보상배율, 순차입비율.\n"
        "5) 각 지표별로 대상과 peer를 숫자로 직접 비교하고, '대비 낮은/높은/우수한/낮은 수준' 등 평가 수사를 섞어 자연스럽게 서술.\n"
        "6) 마지막에 단기 재무 안정성 종합 평가 한 문장.\n"
        "7) 회사채 등급이 있으면 언급(특히 대상 시공사).\n"
        "8) 단위 표기: 부채비율/유동비율/순차입비율은 '%' 또는 '배'(샘플 톤 — 예: '부채비율은 1.5배'). 이자보상배율은 반드시 '배'. 절대 '%p' 금지.\n"
        "9) 수치 없는 peer(n/a)는 해당 지표에서 자연스럽게 제외.\n"
        "10) 출력은 반드시 JSON: {\"서술\": \"...\"}. 다른 텍스트·마크다운 금지."
    )
    ctx_json = _json.dumps(context, ensure_ascii=False, indent=2)
    user = f"[입력]\n{ctx_json}\n\n[출력]\n"

    last_err = None
    for attempt in range(LLM_MAX_RETRIES + 1):
        text, _news = _llm_invoke(system, user, use_web_search=False, max_tokens=2000)
        if text is None:
            last_err = "LLM 호출 실패"
            print(f"  [LLM 시트4] 시도 {attempt+1} 실패")
            continue
        try:
            start = text.find("{")
            end = text.rfind("}")
            if start < 0 or end < 0:
                raise ValueError(f"JSON 경계 없음: {text[:200]}")
            parsed = _json.loads(text[start:end + 1])
            s = parsed.get("서술", "")
            if isinstance(s, str) and len(s.strip()) >= 100:
                return s.strip()
            raise ValueError("서술 짧음")
        except Exception as e:
            last_err = e
            print(f"  [LLM 시트4] 파싱 실패 시도 {attempt+1}: {e}")
    print(f"  [LLM 시트4] 최종 실패 → 규칙 기반 폴백 ({last_err})")
    return None


def _generate_section4_narrative_rulebased(context):
    """시트4 서술문 규칙 기반 폴백 (간단 비교)."""
    target = context["대상시공사"]
    entries = context["회사별"]
    tgt = entries.get(target, {})
    peers = [n for n in entries if n != target]

    def _fmt_val(v, unit=""):
        if v is None:
            return "n/a"
        return f"{v}{unit}"

    s = f"{context.get('기준시점', '')} 기준 시공사({target})의 주요 재무지표를 Peer 시공사({', '.join(peers)})와 비교한 결과, "
    for metric, unit in [("부채비율_pct", "%"), ("유동비율_pct", "%"), ("이자보상배율_배", "배"), ("순차입비율_pct", "%")]:
        tv = tgt.get(metric)
        label = metric.split("_")[0]
        s += f"{label}은(는) 시공사 {_fmt_val(tv, unit)}"
        for p in peers:
            pv = entries.get(p, {}).get(metric)
            s += f", {p} {_fmt_val(pv, unit)}"
        s += "로 나타났으며, "
    s += "전반적인 단기 재무 안정성은 Peer 시공사와 비교 가능한 수준으로 판단됩니다."
    return s


def generate_section4_narrative(context):
    """하이브리드 래퍼: 캐시 → LLM → 규칙 폴백."""
    key = _cache_key({"kind": "section4", "ctx": context})
    cpath = _cache_path(context.get("대상시공사", "unknown"), context.get("기준시점"), key)
    cached = _cache_load(cpath)
    if cached and "출력" in cached:
        print(f"  [LLM 시트4] 캐시 히트: {os.path.basename(cpath)}")
        return cached["출력"]
    parsed = _llm_generate_section4(context)
    if parsed:
        _cache_save(cpath, {"컨텍스트": context, "출력": parsed})
        return parsed
    return _generate_section4_narrative_rulebased(context)


# ──────────────────────────────────────────────
# 시트5: 매출구성 및 수주현황
# ──────────────────────────────────────────────
def _generate_section5_narrative(company_name, sales_data):
    """시트5 서술문: 매출구성 및 수주현황 분석.
    sales_data: fetch_multi_period_sales() 반환값.
    """
    if not sales_data:
        return []

    periods = sales_data.get("periods", [])
    segments = sales_data.get("segments", [])
    totals = sales_data.get("totals", [])
    internal = sales_data.get("internal", [])
    order_backlog = sales_data.get("order_backlog", [])

    if not periods or not segments:
        return []

    cur_label = periods[0]["label"] if periods else ""
    # 전년동기 라벨: Q1/2/3 모드면 idx=1이 전년동기, Q4 모드면 idx=1이 직전년
    has_prev_q = len(periods) > 1 and periods[1].get("kind") == "q"

    texts = []
    sentences = []

    # ── 1. 매출구성 개요 ──
    if totals and totals[0]:
        total_cur = totals[0]
        total_억 = _fmt_억(total_cur * 1_000_000)  # 백만원 → 원
        s = f"{cur_label} 누적 기준 연결 매출액은 약 {total_억} 규모로"

        # 부문별 비율 상위 순으로 서술
        seg_ratios = []
        for seg in segments:
            if seg["ratios"] and seg["ratios"][0] > 0:
                seg_ratios.append((seg["segment"], seg["ratios"][0]))
        seg_ratios.sort(key=lambda x: -x[1])

        if seg_ratios:
            parts = []
            for seg_name, ratio in seg_ratios:
                parts.append(f"{seg_name} {ratio:.1f}%")
            s += ", 사업부문별 매출 비중은 " + ", ".join(parts) + "로 구성되어 있습니다."
        else:
            s += "."
        sentences.append(s)

    # ── 2. 전년동기 대비 부문별 변화 ──
    if has_prev_q and len(totals) > 1 and totals[1]:
        # 부문별 비중 변화
        increased_segs = []
        decreased_segs = []
        for seg in segments:
            if len(seg["ratios"]) >= 2 and seg["ratios"][0] > 0:
                cur_r = seg["ratios"][0]
                prev_r = seg["ratios"][1]
                diff_r = cur_r - prev_r
                if abs(diff_r) >= 2.0:  # 2%p 이상 변화만
                    if diff_r > 0:
                        increased_segs.append((seg["segment"], diff_r))
                    else:
                        decreased_segs.append((seg["segment"], diff_r))

        if increased_segs or decreased_segs:
            if decreased_segs and increased_segs:
                dec_names = [f"{s[0]} 부문" for s in decreased_segs]
                inc_names = [f"{s[0]}" for s in increased_segs]
                sentences.append(
                    f"전년 동기 대비 {', '.join(dec_names)} 매출 비중은 하락한 반면, "
                    f"{', '.join(inc_names)} 부문 비중이 확대되면서 매출 구조가 일부 다변화된 모습입니다."
                )
            elif decreased_segs:
                dec_names = [f"{s[0]} 부문" for s in decreased_segs]
                sentences.append(f"전년 동기 대비 {', '.join(dec_names)} 매출 비중이 하락하였습니다.")
            elif increased_segs:
                inc_names = [f"{s[0]} 부문" for s in increased_segs]
                sentences.append(
                    f"전년 동기 대비 {', '.join(inc_names)} 비중이 확대되면서 매출 구조가 일부 다변화된 모습입니다."
                )

    # ── 3. 내부거래 ──
    if internal and internal[0] and abs(internal[0]) > 0:
        int_ratio = abs(internal[0]) / totals[0] * 100 if (totals and totals[0]) else 0
        if int_ratio >= 0.5:
            sentences.append(
                f"한편 연결 기준 내부거래 차감액은 약 {_fmt_억(abs(internal[0]) * 1_000_000)}으로 "
                f"전체 매출 대비 {int_ratio:.1f}% 수준입니다."
            )

    # ── 4. 수주잔고 ──
    if order_backlog:
        cur_bl = order_backlog[0] if order_backlog else None
        if cur_bl and cur_bl.get("value"):
            bl_val = cur_bl["value"]  # 백만원 단위
            bl_억 = _fmt_억(bl_val * 1_000_000)
            bl_label = cur_bl.get("label", cur_label)
            s = f"{bl_label} 기준 시공사의 기말 수주잔고는 {bl_억}으로"

            # 전년 대비 비교 (연말 기준 — order_backlog[1]이 직전 연말)
            prev_bl = next((b for b in order_backlog[1:] if b.get("value")), None)
            if prev_bl and prev_bl["value"]:
                diff = bl_val - prev_bl["value"]
                pct = abs(diff) / abs(prev_bl["value"]) * 100
                direction = "증가" if diff > 0 else "감소"
                s += f", {prev_bl['label']}({_fmt_억(prev_bl['value'] * 1_000_000)}) 대비 " \
                     f"{pct:.1f}% {direction}하였습니다"
            else:
                s += " 있습니다"
            sentences.append(s + ".")

            # 수주잔고/매출액 배율 (연 환산)
            if totals and totals[0]:
                # 분기 누적이면 연환산 (kind='q' → 4/분기수)
                annual_rev = totals[0]
                if periods[0].get("kind") == "q":
                    q_map = {"1분기": 1, "2분기": 2, "3분기": 3}
                    for k, v in q_map.items():
                        if k in cur_label:
                            annual_rev = totals[0] / v * 4
                            break
                if annual_rev > 0:
                    cover = bl_val / annual_rev
                    sentences.append(
                        f"이는 연 환산 매출액 대비 약 {cover:.1f}배 수준으로, "
                        f"중기적 매출 기반이 {'안정적으로 유지' if cover >= 2.0 else '유지'}되고 있는 것으로 판단됩니다."
                    )

    para = " ".join(sentences)
    if para:
        texts.append(para)
    return texts


# ──────────────────────────────────────────────
# 시트1 회사의 개요 — 출력
# ──────────────────────────────────────────────
SHEET1_FIELD_ORDER = [
    "업체명", "설립일", "대표자", "주요주주", "시공능력", "업종명",
    "기업규모", "기업형태", "자본금", "종업원수", "브랜드명",
    "신용등급", "본사주소", "사업자번호", "홈페이지",
]


def _format_sheet1_value(field, value):
    """시트1 main_info 값을 표시용 문자열로 변환."""
    if value is None or value == "":
        return "-"
    if field == "자본금":
        if isinstance(value, (int, float)):
            return f"{value:,.0f}백만원"
        return str(value)
    if field == "신용등급":
        if not isinstance(value, list) or not value:
            return "-"
        lines = []
        for it in value:
            if not isinstance(it, dict):
                lines.append(str(it))
                continue
            d = it.get("날짜", "")
            g = it.get("구분", "")
            r = it.get("등급", "")
            ag = it.get("기관", "")
            parts = [x for x in (d, g, r, ag) if x]
            lines.append(" / ".join(parts))
        return "\n".join(lines)
    return str(value)


def write_sheet1_company_overview(wb, company_name, sheet1_data, chosen_period,
                                    basic_info=None, shigong_info=None,
                                    bs_capital_million=None):
    """시트1: 회사의 개요 — 서술문 + 주요 현황 표(15행).
    sheet1_data: parse_sheet1_via_llm 결과 (None 가능 — 정형 데이터로 fallback).
    bs_capital_million: 시트2 BS의 가장 최신 자본금(백만원) — LLM이 raw에서 못 찾았을 때 fallback.
    """
    # 기존 빈 시트가 있으면 제거하고 새로 생성
    if "1. 회사의 개요" in wb.sheetnames:
        del wb["1. 회사의 개요"]
    ws = wb.create_sheet("1. 회사의 개요", 0)
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 60
    for ch in range(4, 13):
        ws.column_dimensions[get_column_letter(ch)].width = 12

    out_row = 1
    apply_cell(ws, out_row, 2, "(1) 회사의 개요", font=TITLE_FONT)
    out_row += 2

    year, quarter = chosen_period
    period_str = f"{year}년 {quarter}"

    # 서술문
    narrative = (sheet1_data or {}).get("narrative") if sheet1_data else None
    if not narrative and basic_info:
        # fallback: 정형 데이터로 1문장 생성
        cn = basic_info.get("corp_name", company_name)
        est = basic_info.get("est_dt", "")
        if len(est) == 8:
            est_disp = f"{est[:4]}년 {int(est[4:6])}월 {int(est[6:8])}일"
        else:
            est_disp = ""
        rank_text = ""
        if shigong_info and shigong_info.get("rank"):
            rank_text = f" (시공능력평가 {shigong_info['rank']}위)"
        narrative = f"본 사업의 시공사인 {cn}({est_disp} 설립)은 종합건설업을 영위하는 건설사입니다{rank_text}."

    if narrative:
        c = apply_cell(ws, out_row, 2, narrative, font=DATA_FONT,
                       alignment=Alignment(wrap_text=True, vertical="top"))
        ws.merge_cells(start_row=out_row, start_column=2,
                       end_row=out_row, end_column=12)
        ws.row_dimensions[out_row].height = 60
        out_row += 2

    # 주요 현황 표
    apply_cell(ws, out_row, 2, f"시공사 주요 현황 – {company_name}", font=SECTION_FONT)
    out_row += 1
    apply_cell(ws, out_row, 2, "구분", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    apply_cell(ws, out_row, 3, "내용", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    out_row += 1

    main_info = (sheet1_data or {}).get("main_info") or {}

    # 정형 데이터 fallback 보강 (LLM이 비웠을 때)
    if basic_info:
        if not main_info.get("업체명"):
            main_info["업체명"] = basic_info.get("corp_name", company_name)
        if not main_info.get("대표자"):
            main_info["대표자"] = basic_info.get("ceo_nm")
        if not main_info.get("본사주소"):
            main_info["본사주소"] = basic_info.get("adres")
        if not main_info.get("사업자번호"):
            br = basic_info.get("bizr_no", "")
            if br and len(br) == 10 and br.isdigit():
                main_info["사업자번호"] = f"{br[:3]}-{br[3:5]}-{br[5:]}"
            elif br:
                main_info["사업자번호"] = br
        if not main_info.get("홈페이지"):
            main_info["홈페이지"] = basic_info.get("hm_url")
        if not main_info.get("설립일"):
            est = basic_info.get("est_dt", "")
            if len(est) == 8:
                main_info["설립일"] = f"{est[:4]}.{est[4:6]}.{est[6:8]}"
    if shigong_info and not main_info.get("시공능력"):
        rank = shigong_info.get("rank")
        amt = shigong_info.get("toggun_amount")
        yr = shigong_info.get("year") or year
        if rank and amt:
            main_info["시공능력"] = f"{rank}위 ({yr}년, 토건 시평액 {amt:,}백만원)"
        elif rank:
            main_info["시공능력"] = f"{rank}위 ({yr}년)"
    # 자본금 fallback — LLM이 raw에서 못 찾았으면 시트2 BS에서 받은 값 사용
    if bs_capital_million is not None:
        cur = main_info.get("자본금")
        if cur is None or cur == "" or cur == "-":
            main_info["자본금"] = int(bs_capital_million)

    for field in SHEET1_FIELD_ORDER:
        val = main_info.get(field)
        disp = _format_sheet1_value(field, val)
        apply_cell(ws, out_row, 2, field, font=Font(bold=True, size=10),
                   fill=HEADER_FILL, alignment=Alignment(horizontal="center"))
        # 줄바꿈 포함 가능
        cell = apply_cell(ws, out_row, 3, disp, font=DATA_FONT,
                          alignment=Alignment(wrap_text=True, vertical="top"))
        ws.merge_cells(start_row=out_row, start_column=3,
                       end_row=out_row, end_column=12)
        # 신용등급은 여러 줄 → 행 높이 조정
        if field == "신용등급" and isinstance(val, list) and val:
            ws.row_dimensions[out_row].height = max(15, 14 * len(val))
        else:
            ws.row_dimensions[out_row].height = 18
        out_row += 1

    out_row += 1
    src = f"(※ Source: DART, {period_str} 연결 기준 / 신용등급 웹검색)"
    apply_cell(ws, out_row, 2, src, font=Font(size=9, italic=True, color="666666"))

    return ws


def write_sheet9_overall_opinion(wb, company_name, sheet9_data, chosen_period):
    """시트9: 시공사 종합의견 — 주제 2개 + 종합의견 단락.
    sheet9_data: parse_sheet9_via_llm 결과 (None이면 빈 시트)."""
    if "9. 시공사 종합의견" in wb.sheetnames:
        del wb["9. 시공사 종합의견"]
    ws = wb.create_sheet("9. 시공사 종합의견")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 18
    for ch in range(3, 13):
        ws.column_dimensions[get_column_letter(ch)].width = 12

    out_row = 1
    apply_cell(ws, out_row, 2, "(9) 시공사 종합의견", font=TITLE_FONT)
    out_row += 2

    if not sheet9_data:
        apply_cell(ws, out_row, 2, "[작성 실패 — LLM 호출 실패 또는 데이터 부족]",
                   font=Font(color="999999", italic=True))
        return ws

    topics = sheet9_data.get("topics") or []
    summary = sheet9_data.get("summary") or ""

    def _write_paragraph(label, body):
        nonlocal out_row
        if label:
            apply_cell(ws, out_row, 2, label, font=SECTION_FONT)
            ws.merge_cells(start_row=out_row, start_column=2,
                           end_row=out_row, end_column=12)
            out_row += 1
        if body:
            cell = apply_cell(ws, out_row, 2, body, font=DATA_FONT,
                              alignment=Alignment(wrap_text=True, vertical="top"))
            ws.merge_cells(start_row=out_row, start_column=2,
                           end_row=out_row, end_column=12)
            # 줄당 ~50자 가정, 본문 길이에 따라 행 높이 추정
            n_lines = max(3, (len(body) // 50) + 1)
            ws.row_dimensions[out_row].height = 15 * n_lines
            out_row += 2

    # 1) topic1, 2) topic2
    for i, topic in enumerate(topics[:2], start=1):
        title = topic.get("title") if isinstance(topic, dict) else None
        body = topic.get("body") if isinstance(topic, dict) else None
        _write_paragraph(f"{i}) {title}" if title else f"{i})", body or "")

    # 3) 종합의견
    if summary:
        _write_paragraph("3) 종합의견", summary)

    return ws


def write_sheet5_sales_orders(wb, company_name, sales_data, chosen_period):
    """시트5: 매출구성 및 수주현황 테이블 + 서술문.
    sales_data: fetch_multi_period_sales() 반환값.
    chosen_period: (year, quarter) 기준시점.
    """
    ws = wb.create_sheet("5. 매출구성 및 수주현황")

    # 열 너비
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 18

    if not sales_data or not sales_data.get("segments"):
        ws.cell(row=1, column=2, value="(5) 매출구성 및 수주현황").font = TITLE_FONT
        ws.cell(row=3, column=2, value="[데이터 없음 — 사업보고서 매출실적 표 미확인]").font = Font(color="999999", italic=True)
        return ws

    periods = sales_data["periods"]      # [{"label": ..., "kind": ...}, ...]
    segments = sales_data["segments"]    # [{"segment", "amounts", "ratios"}, ...]
    internal = sales_data.get("internal", [])
    totals = sales_data.get("totals", [])         # 부문 단순합 (합계 행, 비율 100)
    consolidated = sales_data.get("consolidated", [])  # 연결매출(내부거래 제거) — 조정/연결 행용
    order_backlog = sales_data.get("order_backlog", [])
    n_periods = len(periods)

    # 열 너비 설정 (매출액+비율 2열씩)
    for c in range(3, 3 + n_periods * 2 + 2):
        ws.column_dimensions[get_column_letter(c)].width = 16

    out_row = 1
    ws.cell(row=out_row, column=2, value="(5) 매출구성 및 수주현황").font = TITLE_FONT
    out_row += 2

    # ═══════════════════════════════════════
    # 매출구성 테이블
    # ═══════════════════════════════════════
    ws.cell(row=out_row, column=2,
            value=f"사업부문별 매출액 구성 – {company_name}").font = SECTION_FONT
    # 단위 표시 (마지막 열)
    unit_col = 2 + n_periods * 2
    ws.cell(row=out_row, column=unit_col, value="(단위: 백만원, %)").font = UNIT_FONT
    ws.cell(row=out_row, column=unit_col).alignment = Alignment(horizontal="right")
    out_row += 2

    # 헤더 행1: 구분 + 기간 라벨 (각 2열 병합)
    apply_cell(ws, out_row, 2, "구 분", font=HEADER_FONT, fill=HEADER_FILL,
               alignment=Alignment(horizontal="center"))
    ws.merge_cells(start_row=out_row, start_column=2, end_row=out_row + 1, end_column=2)
    for i, p in enumerate(periods):
        col_start = 3 + i * 2
        apply_cell(ws, out_row, col_start, p["label"], font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
        apply_cell(ws, out_row, col_start + 1, p["label"], font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
        ws.merge_cells(start_row=out_row, start_column=col_start,
                       end_row=out_row, end_column=col_start + 1)
    out_row += 1

    # 헤더 행2: 매출액 / 비율 반복 (B열은 위 행에서 병합됨 — 건드리지 않음)
    for i in range(n_periods):
        col_start = 3 + i * 2
        apply_cell(ws, out_row, col_start, "매출액", font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
        apply_cell(ws, out_row, col_start + 1, "비율", font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
    out_row += 1

    # 데이터 행: 부문별
    for seg in segments:
        apply_cell(ws, out_row, 2, seg["segment"], font=DATA_FONT)
        for i in range(n_periods):
            col_start = 3 + i * 2
            amt = seg["amounts"][i] if i < len(seg["amounts"]) else None
            ratio = seg["ratios"][i] if i < len(seg["ratios"]) else None
            # 금액 (백만원 단위 — fetch_multi_period_sales가 이미 백만원)
            c = apply_cell(ws, out_row, col_start,
                          round(amt) if amt else None,
                          font=DATA_FONT, alignment=Alignment(horizontal="right"))
            if amt:
                c.number_format = "#,##0"
            # 비율
            c2 = apply_cell(ws, out_row, col_start + 1,
                           round(ratio, 1) if ratio else None,
                           font=DATA_FONT, alignment=Alignment(horizontal="right"))
            if ratio is not None:
                c2.number_format = "0.0"
        out_row += 1

    # 합계 행 (부문 단순합 = 부문합, 비율 합 100)
    apply_cell(ws, out_row, 2, "합 계", font=HEADER_FONT, fill=TOTAL_FILL)
    for i in range(n_periods):
        col_start = 3 + i * 2
        total_v = totals[i] if i < len(totals) else None
        c = apply_cell(ws, out_row, col_start,
                      round(total_v) if total_v else None,
                      font=HEADER_FONT, fill=TOTAL_FILL,
                      alignment=Alignment(horizontal="right"))
        if total_v:
            c.number_format = "#,##0"
        c2 = apply_cell(ws, out_row, col_start + 1, 100.0 if total_v else None,
                       font=HEADER_FONT, fill=TOTAL_FILL,
                       alignment=Alignment(horizontal="right"))
        if total_v:
            c2.number_format = "0.0"
    out_row += 1

    # 내부거래/연결조정 + 연결매출 행
    # 영업부문 매출표는 [부문별 합 → 조정 및 제거(내부거래) → 연결 합계] 구조.
    # consolidated(extras.totals=연결매출)가 부문합과 정상 내부거래 범위(조정폭 12% 이내)면 조정/연결 행 표시.
    # 조정폭이 큰 회사(매출표 파싱 부정확 — GS/포스코 등)는 행 생략하여 오해 방지.
    adj_ratios = [abs(consolidated[i] - totals[i]) / totals[i]
                  for i in range(min(n_periods, len(consolidated)))
                  if consolidated[i] and i < len(totals) and totals[i]]
    show_adj = bool(adj_ratios) and all(r < 0.12 for r in adj_ratios) \
        and any(r > 0.001 for r in adj_ratios)
    if show_adj:
        apply_cell(ws, out_row, 2, "내부거래/연결조정", font=DATA_FONT)
        for i in range(n_periods):
            col_start = 3 + i * 2
            cons_i = consolidated[i] if i < len(consolidated) else None
            if cons_i and i < len(totals) and totals[i]:
                adj = round(cons_i - totals[i])
                c = apply_cell(ws, out_row, col_start, adj,
                              font=DATA_FONT, alignment=Alignment(horizontal="right"))
                c.number_format = "#,##0;(#,##0)"
            else:
                apply_cell(ws, out_row, col_start, None, font=DATA_FONT)
            apply_cell(ws, out_row, col_start + 1, None, font=DATA_FONT)
        out_row += 1

        apply_cell(ws, out_row, 2, "연결 매출", font=HEADER_FONT, fill=TOTAL_FILL)
        for i in range(n_periods):
            col_start = 3 + i * 2
            cons_i = consolidated[i] if i < len(consolidated) else None
            c = apply_cell(ws, out_row, col_start,
                          round(cons_i) if cons_i else None,
                          font=HEADER_FONT, fill=TOTAL_FILL,
                          alignment=Alignment(horizontal="right"))
            if cons_i:
                c.number_format = "#,##0"
            apply_cell(ws, out_row, col_start + 1, None, font=HEADER_FONT, fill=TOTAL_FILL)
        out_row += 1

    # Source 표시
    out_row += 1
    ws.cell(row=out_row, column=2,
            value="(※ Source: DART, 부문별 합계 기준 / 연결 매출은 내부거래 제거 후)").font = Font(size=8, italic=True)
    out_row += 3

    # ═══════════════════════════════════════
    # 수주잔고 테이블
    # ═══════════════════════════════════════
    if order_backlog and any(b.get("value") for b in order_backlog):
        ws.cell(row=out_row, column=2,
                value=f"수주잔고 – {company_name}").font = SECTION_FONT
        bl_n = len(order_backlog)
        unit_col_bl = 2 + bl_n
        ws.cell(row=out_row, column=unit_col_bl, value="(단위: 억원)").font = UNIT_FONT
        ws.cell(row=out_row, column=unit_col_bl).alignment = Alignment(horizontal="right")
        out_row += 2

        # 헤더
        apply_cell(ws, out_row, 2, "구 분", font=HEADER_FONT, fill=HEADER_FILL,
                   alignment=Alignment(horizontal="center"))
        for i, bl in enumerate(order_backlog):
            apply_cell(ws, out_row, 3 + i, bl.get("label", ""),
                      font=HEADER_FONT, fill=HEADER_FILL,
                      alignment=Alignment(horizontal="center"))
        out_row += 1

        # 수주잔고 데이터 (백만원 → 억원)
        apply_cell(ws, out_row, 2, "기말 수주잔고", font=DATA_FONT)
        for i, bl in enumerate(order_backlog):
            val = bl.get("value")
            if val:
                억원 = round(val / 100)  # 백만원 → 억원
                c = apply_cell(ws, out_row, 3 + i, 억원,
                              font=DATA_FONT, alignment=Alignment(horizontal="right"))
                c.number_format = "#,##0"
            else:
                apply_cell(ws, out_row, 3 + i, None, font=DATA_FONT)
        out_row += 1

        # 수주잔고/매출액 배율 행
        # 주의: order_backlog(4기간)과 totals(분기 모드 시 5기간 [당분기,전년동기,전기,전전기,전전전기])는
        # 인덱스가 다르므로 라벨로 매칭해야 함 (i 직접 매칭 시 전년동기 컬럼만큼 밀림)
        apply_cell(ws, out_row, 2, "수주잔고/매출액(배)", font=DATA_FONT)
        for i, bl in enumerate(order_backlog):
            val = bl.get("value")
            bl_label = bl.get("label", "")
            rev_idx = next((j for j, p in enumerate(periods)
                            if p.get("label") == bl_label), None)
            if val and rev_idx is not None and rev_idx < len(totals) \
                    and totals[rev_idx] and totals[rev_idx] > 0:
                rev = totals[rev_idx]
                if periods[rev_idx].get("kind") == "q":
                    q_map = {"1분기": 1, "2분기": 2, "3분기": 3}
                    for k, v in q_map.items():
                        if k in (periods[rev_idx].get("label") or ""):
                            rev = totals[rev_idx] / v * 4
                            break
                cover = val / rev if rev > 0 else None
                if cover is not None:
                    c = apply_cell(ws, out_row, 3 + i, round(cover, 1),
                                  font=DATA_FONT, alignment=Alignment(horizontal="right"))
                    c.number_format = "0.0"
                else:
                    apply_cell(ws, out_row, 3 + i, None, font=DATA_FONT)
            else:
                apply_cell(ws, out_row, 3 + i, None, font=DATA_FONT)
        out_row += 1

        out_row += 1
        ws.cell(row=out_row, column=2,
                value="(※ Source: DART, 각 기간별 연결 기준)").font = Font(size=8, italic=True)
        note_row = out_row + 1
        if any(p.get("kind") == "q" for p in periods):
            ws.cell(row=note_row, column=2,
                    value="(주1) 분기 수주잔고/매출액은 연 환산 매출액 기준임.").font = Font(size=8, italic=True)
        out_row = note_row + 2

    # ═══════════════════════════════════════
    # 서술문
    # ═══════════════════════════════════════
    narratives = _generate_section5_narrative(company_name, sales_data)
    if narratives:
        out_row += 1
        for text in narratives:
            ws.cell(row=out_row, column=2, value=text).font = DATA_FONT
            ws.cell(row=out_row, column=2).alignment = Alignment(wrap_text=True)
            out_row += 2

    return ws


def write_peer_comparison(wb, company_name, target_corp_code, bs_periods):
    """시트4: PEER 시공사 비교 작성."""
    ws = wb.create_sheet("4. PEER 시공사 비교")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 28

    out_row = 1
    ws.cell(row=out_row, column=2, value="(4) PEER 시공사 주요 재무지표 비교").font = TITLE_FONT
    out_row += 2

    # 시공능력평가 로드
    shigong_list = load_shigong_rankings()
    if not shigong_list:
        ws.cell(row=out_row, column=2,
                value="[시공능력평가 파일을 찾을 수 없어 PEER 비교 섹션을 생성할 수 없습니다.]").font = Font(color="999999", italic=True)
        return ws

    corp_cache = _load_shigong_corp_cache()

    # 대상 순위 찾기
    target_rank = None
    if target_corp_code:
        target_rank = find_shigong_entry_by_corp(target_corp_code, shigong_list, corp_cache)
    if target_rank is None:
        # 이름 기반 fallback: 영한 약어 치환 + 복합 약어 변형까지 시도
        # (공용 테이블 — 복합/긴 패턴이 먼저 오도록 정렬되어 있음)
        alias_rules = ENG_KOR_ALIASES
        def _variants(s):
            # 공백·괄호·주식회사 제거 (단, &는 복합 약어 매칭 위해 유지)
            s0 = s.replace("(주)", "").replace("㈜", "").replace("주식회사", "").replace(" ", "").strip()
            results = {s0}
            # 반복 적용 (복합 치환 후 단일이 다시 반영될 수 있음)
            for _ in range(2):
                new_set = set(results)
                for cand in results:
                    for eng, kor in alias_rules:
                        if eng in cand:
                            new_set.add(cand.replace(eng, kor))
                        if kor in cand:
                            new_set.add(cand.replace(kor, eng))
                results = new_set
            # & 제거 변형도 추가 (이미 치환된 것들 포함)
            no_amp = {r.replace("&", "") for r in results}
            results |= no_amp
            return {v for v in results if v}

        target_variants = _variants(company_name)
        for rank, name, _, _, _ in shigong_list[:200]:
            name_variants = _variants(name)
            for tv in target_variants:
                for nv in name_variants:
                    if tv == nv or (len(tv) >= 3 and tv in nv) or (len(nv) >= 3 and nv in tv):
                        target_rank = rank
                        print(f"  [시트4] 이름 fallback 매칭: {company_name} → {name}")
                        break
                if target_rank is not None:
                    break
            if target_rank is not None:
                break

    if target_rank is None:
        ws.cell(row=out_row, column=2,
                value=f"[대상 시공사({company_name})를 토건 시공능력평가 순위에서 찾지 못했습니다.]").font = Font(color="999999", italic=True)
        return ws

    print(f"  [시트4] 대상 {company_name} 시평순위: {target_rank}위")

    # Peer 순위 선정
    peer_ranks = get_peer_ranks(target_rank, len(shigong_list), count=4)
    print(f"  [시트4] Peer 순위: {peer_ranks}")

    # Peer 엔트리 (rank → 시공능력평가 정보)
    rank_map = {r[0]: r for r in shigong_list}
    target_entry = rank_map.get(target_rank)

    # Peer 재무데이터 확보 + snapshot 추출
    target_period = bs_periods[0] if bs_periods else None

    def _short_name(raw):
        n = str(raw).replace("(주)", "").replace("㈜", "").replace("주식회사", "").strip()
        return n

    # 순위-엔트리-스냅샷을 수집 시점에 함께 묶어 zip 어긋남(순위가 다른 회사에
    # 붙는 오류)을 원천 차단 — 실제 확보된 엔트리만 튜플로 유지
    peer_rows = []  # [(rank, display_name, entry, snap), ...]
    for r in peer_ranks:
        entry = rank_map.get(r)
        if not entry:
            print(f"  [시트4] Peer #{r} 시평 엔트리 없음 — 제외")
            continue
        raw_name = entry[1]
        short = _short_name(raw_name)
        print(f"  [시트4] Peer #{r} {raw_name} 재무데이터 확보...")
        # peer corp_code + DART 공식명 조회 (영한 표기 차이 해결)
        pcc, p_official = _find_corp_info_by_name(raw_name)
        fp = ensure_peer_financial_file(raw_name, peer_corp_code=pcc,
                                        peer_official_name=p_official,
                                        target_period=target_period)
        snap = extract_peer_snapshot(fp, target_period) if fp else None
        peer_rows.append((r, short, entry, snap))

    peer_ranks = [pr[0] for pr in peer_rows]
    peer_names_display = [pr[1] for pr in peer_rows]
    peer_entries = [pr[2] for pr in peer_rows]
    peer_snaps = [pr[3] for pr in peer_rows]

    # 대상 시공사 snapshot (자신의 재무데이터 파일에서 추출)
    target_filepath = find_input_file(company_name)
    target_snap = extract_peer_snapshot(target_filepath, target_period) if target_filepath else None

    # 회사채등급 LLM 조회
    all_names = [_short_name(company_name)] + peer_names_display
    ratings = _llm_fetch_credit_ratings(all_names)

    # 표 작성 — 행: 지표, 열: 대상 + peer들
    header_row = out_row
    ws.cell(row=header_row, column=2, value="구 분").font = HEADER_FONT
    ws.cell(row=header_row, column=2).fill = HEADER_FILL
    ws.cell(row=header_row, column=2).border = THIN_BORDER
    ws.cell(row=header_row, column=2).alignment = Alignment(horizontal="center", vertical="center")

    columns = [(_short_name(company_name), target_entry, target_snap)]
    for i, entry in enumerate(peer_entries):
        columns.append((peer_names_display[i], entry, peer_snaps[i]))

    for i, (name, _entry, _snap) in enumerate(columns):
        c = ws.cell(row=header_row, column=3 + i, value=name)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(3 + i)].width = 18

    out_row += 1

    # 행 정의 — 금액·비율 행은 하단 [산출근거] 블록(원 단위 raw)을 참조하는 수식으로 기록
    def _from_entry(entry, idx):
        if not entry:
            return None
        return entry[idx]

    def _from_snap(snap, key):
        if not snap:
            return None
        return snap.get(key)

    def _num(snap, key):
        v = _from_snap(snap, key)
        return v if isinstance(v, (int, float)) else None

    # 산출근거 블록 위치 (표 18행 + 공백 + 주석4행 + 공백 + 제목)
    HELPER_KEYS = [
        "매출액", "영업이익", "유동자산", "현금및현금성자산", "유동부채",
        "단기차입금및유동성장기부채", "자산총계", "부채총계", "자본총계", "자본금",
        "단기금융상품", "차입금의존도",
    ]
    first_data_row = out_row
    helper_title_row = first_data_row + 24
    helper_start = helper_title_row + 1
    hrow = {k: helper_start + i for i, k in enumerate(HELPER_KEYS)}

    def _href(L, key):
        return f"{L}{hrow[key]}"

    def _mn_formula(key):
        # 원 → 백만원 반올림 수식 (raw 값 없으면 n/a)
        def gen(L, s, e, name):
            if _num(s, key) is None:
                return None
            return f"=ROUND({_href(L, key)}/1000000,0)"
        return gen

    def _netdebt_expr(L):
        # 순차입부채(원) = 차입금의존도/100×자산총계 - 현금및현금성자산 - 단기금융상품
        return (f"{_href(L, '차입금의존도')}/100*{_href(L, '자산총계')}"
                f"-{_href(L, '현금및현금성자산')}-{_href(L, '단기금융상품')}")

    def _netdebt_ok(s):
        return _num(s, "차입금의존도") is not None and _num(s, "자산총계") is not None

    def _ratio_formula(num_key, den_key):
        def gen(L, s, e, name):
            if _num(s, num_key) is None or _num(s, den_key) is None:
                return None
            return f"=ROUND({_href(L, num_key)}/{_href(L, den_key)}*100,1)"
        return gen

    def _netdebt_formula(L, s, e, name):
        if not _netdebt_ok(s):
            return None
        return f"=ROUND(({_netdebt_expr(L)})/1000000,0)"

    def _netdebt_ratio_formula(L, s, e, name):
        if not _netdebt_ok(s) or _num(s, "자본총계") is None:
            return None
        eq = _href(L, "자본총계")
        nd = _netdebt_expr(L)
        return f'=IF(AND({eq}>0,({nd})>0),ROUND(({nd})/{eq}*100,1),"n/a")'

    rows_def = [
        ("시공순위", lambda L, s, e, name: (f"{e[0]}위" if e else None), "text"),
        ("시공능력평가", lambda L, s, e, name: _from_entry(e, 2), "int"),
        ("회사채등급", lambda L, s, e, name: ratings.get(name, "n/a"), "text"),
        ("매출액", _mn_formula("매출액"), "int"),
        ("영업이익", _mn_formula("영업이익"), "int"),
        ("유동자산", _mn_formula("유동자산"), "int"),
        ("현금및현금성자산", _mn_formula("현금및현금성자산"), "int"),
        ("유동부채", _mn_formula("유동부채"), "int"),
        ("단기차입금 및 유동성장기부채", _mn_formula("단기차입금및유동성장기부채"), "int"),
        ("자산총계", _mn_formula("자산총계"), "int"),
        ("부채총계", _mn_formula("부채총계"), "int"),
        ("자본총계", _mn_formula("자본총계"), "int"),
        ("자본금", _mn_formula("자본금"), "int"),
        ("순차입부채", _netdebt_formula, "int"),
        ("부채비율", _ratio_formula("부채총계", "자본총계"), "pct"),
        ("유동비율", _ratio_formula("유동자산", "유동부채"), "pct"),
        ("이자보상배율", lambda L, s, e, name: _from_snap(s, "이자보상배율"), "ratio"),
        ("순차입비율", _netdebt_ratio_formula, "pct"),
    ]

    for label, gen, vtype in rows_def:
        c = ws.cell(row=out_row, column=2, value=label)
        c.font = DATA_FONT
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="left")
        for i, (cname, centry, csnap) in enumerate(columns):
            v = gen(get_column_letter(3 + i), csnap, centry, cname)
            cell = ws.cell(row=out_row, column=3 + i)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="right")
            cell.font = DATA_FONT
            if v is None or v == "n/a":
                cell.value = "n/a"
                cell.alignment = Alignment(horizontal="center")
            elif vtype == "text":
                cell.value = v
                cell.alignment = Alignment(horizontal="center")
            elif vtype == "int":
                cell.value = v
                cell.number_format = "#,##0"
            elif vtype == "pct":
                cell.value = v
                cell.number_format = '0.0"%"'
            elif vtype == "ratio":
                cell.value = v
                cell.number_format = '0.0"배"'
        out_row += 1

    out_row += 1
    ws.cell(row=out_row, column=2,
            value="(※ Source: DART 기반 산출 및 LLM 웹검색, 단위: 백만원, %, 배)").font = Font(size=8, italic=True)
    out_row += 1
    ws.cell(row=out_row, column=2,
            value="(주1) 순차입부채 = 총차입부채(차입금의존도×자산총계 역산) - 현금및현금성자산(단기금융상품 포함). 음수인 경우 순차입비율은 n/a 표기.").font = Font(size=8, italic=True)
    out_row += 1
    ws.cell(row=out_row, column=2,
            value="(주2) 시공순위/시공능력평가액은 '2025년 종합건설사업자 시공능력평가(토건)' 기준.").font = Font(size=8, italic=True)
    out_row += 1
    ws.cell(row=out_row, column=2,
            value="(주3) 표의 금액·비율은 하단 [산출근거] 블록(원 단위 raw)을 참조하는 수식. 이자보상배율은 재무비율 시트 원천값(금융비용 raw 미보유).").font = Font(size=8, italic=True)

    # 회사별 실제 사용 기준시점이 대상 기준시점과 다르면 명시 (silent fallback 가시화)
    period_mismatch = any(
        snap and snap.get("_period") and target_period and snap["_period"] != target_period
        for _n, _e, snap in columns
    )
    if period_mismatch:
        notes = []
        for cname, _e, snap in columns:
            p = snap.get("_period") if snap else None
            notes.append(f"{cname}: {period_label(*p) if p else 'n/a'}")
        out_row += 1
        ws.cell(row=out_row, column=2,
                value="(주4) 회사별 재무수치 기준시점 — " + ", ".join(notes)
                      + " (일부 회사는 대상 기준시점 데이터 미보유로 다른 시점 사용)").font = Font(size=8, italic=True, color="CC0000")

    # ── [산출근거] 블록: 원 단위 raw 값 (상단 표의 수식 참조 대상) ──
    ws.cell(row=helper_title_row, column=2,
            value="[산출근거] DART 재무데이터 raw 값 (단위: 원, 차입금의존도는 %)").font = Font(size=9, bold=True)
    for k in HELPER_KEYS:
        r = hrow[k]
        label = "차입금의존도(%)" if k == "차입금의존도" else k
        lc = ws.cell(row=r, column=2, value=label)
        lc.font = Font(size=8)
        lc.border = THIN_BORDER
        for i, (cname, centry, csnap) in enumerate(columns):
            v = _num(csnap, k)
            # 현금성 항목은 미공시 시 0 처리 (extract_peer_snapshot 로직과 동일)
            if v is None and k in ("현금및현금성자산", "단기금융상품") and _netdebt_ok(csnap):
                v = 0
            cell = ws.cell(row=r, column=3 + i)
            cell.font = Font(size=8)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="right")
            if v is None:
                cell.value = "n/a"
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.value = v
                cell.number_format = '0.0"%"' if k == "차입금의존도" else "#,##0"
    out_row = helper_start + len(HELPER_KEYS)
    ws.cell(row=out_row, column=2,
            value="(주) 단기금융상품 미공시 회사는 0 처리. 차입금의존도는 DART 재무비율 산출값(소수1자리 반올림).").font = Font(size=8, italic=True)

    # 서술문
    context = _build_section4_context(
        _short_name(company_name), target_rank, target_snap,
        peer_names_display, peer_ranks, peer_snaps, ratings,
    )
    narrative = generate_section4_narrative(context)

    out_row += 2
    ws.cell(row=out_row, column=2, value=narrative).font = DATA_FONT
    ws.cell(row=out_row, column=2).alignment = Alignment(wrap_text=True, vertical="top")

    return ws


# ──────────────────────────────────────────────
# 메인
# ──────────────────────────────────────────────
def main():
    print("=" * 55)
    print("  시공사분석 보고서 자동 생성기")
    print("  재무데이터 엑셀 → 시공사분석 보고서")
    print("  _organized by CIB")
    print("=" * 55)

    if len(sys.argv) > 1:
        company_name = sys.argv[1].strip()
    else:
        company_name = input("\n회사명을 입력하세요: ").strip()
    if not company_name:
        print("회사명을 입력해주세요.")
        return

    # 입력 파일 찾기
    print(f"\n[1/4] 재무데이터 파일 검색")
    input_path = find_input_file(company_name)
    if not input_path:
        print(f"  '{company_name}' 재무데이터 파일을 찾을 수 없습니다.")
        print(f"  먼저 재무데이터_엑셀변환.py로 재무데이터를 생성해주세요.")
        return
    print(f"  → {os.path.basename(input_path)}")

    # FnGuide 교차 검증 자동 실행 (연간+분기 EBITDA) — SKIP_FNGUIDE_VERIFY=1 로 생략 가능.
    # 비상장사 등 FnGuide 미커버 회사는 조회 실패 메시지만 남기고 계속 진행.
    if os.environ.get("SKIP_FNGUIDE_VERIFY") != "1":
        print(f"\n[검증] FnGuide EBITDA 교차 검증...")
        try:
            import subprocess as _sp
            _vp = _sp.run(
                [sys.executable, os.path.join(SCRIPT_DIR, "EBITDA_검증.py"), company_name],
                capture_output=True, text=True, encoding="utf-8", errors="replace",
                timeout=240)
            _vout = _vp.stdout or ""
            for _ln in _vout.splitlines():
                if any(k in _ln for k in ("④ 차이", "EBITDA 일치", "차이 발생", "→ 분기",
                                          "FAIL", "조회 실패", "종목코드를 찾을")):
                    print("   " + _ln.strip())
            _mfail = re.search(r"분기 \d+개 중 OK \d+ / FAIL (\d+)", _vout)
            if _mfail and int(_mfail.group(1)) > 0:
                print("   ⚠ [검증 경고] FnGuide 대비 5% 초과 차이 분기 존재 — "
                      "FNGUIDE검증 폴더의 검증 파일을 확인하세요.")
        except Exception as _e:
            print(f"   [검증 생략] {_e}")

    # 재무데이터 열고 기간 감지
    print(f"\n[2/4] 기간 선택")
    wb_in = load_workbook(input_path, data_only=True)
    ws_bs = wb_in["재무상태표"]
    # 파일 헤더 기반 컬럼↔기간 맵 (IS 헤더 기준). 빌드 날짜와 파일 생성 시점이
    # 달라도 올바른 컬럼을 읽도록 함 (positional 매핑 drift 방지).
    col_map = build_period_col_map(wb_in["손익계산서"]) if "손익계산서" in wb_in.sheetnames else None
    available = detect_periods(ws_bs, col_map)
    if not available:
        print("  데이터가 있는 기간이 없습니다.")
        wb_in.close()
        return

    # 시점 선택 (커맨드라인 두 번째 인자 또는 대화형)
    if len(sys.argv) > 2:
        # 예: python 시공사분석_보고서.py 현대건설 2025_3Q
        arg = sys.argv[2].replace("년", "").replace("분기", "Q").replace("말", "4Q")
        parts = arg.split("_")
        if len(parts) == 2:
            chosen = (parts[0], parts[1])
        else:
            chosen = choose_period(available)
    else:
        chosen = choose_period(available)

    if chosen not in available:
        print(f"  선택한 기간 {period_label(*chosen)}에 데이터가 없습니다.")
        wb_in.close()
        return

    bs_periods, is_periods, ratio_periods = build_report_periods(chosen, available)
    print(f"\n  기준시점: {period_label(*chosen)}")
    print(f"  재무상태표: {[period_label(*p) for p in bs_periods]}")
    print(f"  손익계산서: {[period_label(*p) for p in is_periods]}")
    print(f"  재무비율:  {[period_label(*p) for p in ratio_periods]}")

    # 데이터 읽기
    print(f"\n[3/4] 재무데이터 읽기")

    # 데이터 읽기
    bs_data = read_sheet_data(ws_bs, set(bs_periods), col_map)
    print(f"  재무상태표: {len(bs_data)}개 항목")

    ws_is = wb_in["손익계산서"]
    is_data = read_sheet_data(ws_is, set(is_periods), col_map)
    is_data = accumulate_is_data(ws_is, is_data, is_periods, col_map)
    print(f"  손익계산서: {len(is_data)}개 항목")

    ratio_data = []
    if "재무비율" in wb_in.sheetnames:
        ws_ratio = wb_in["재무비율"]
        ratio_data = read_sheet_data(ws_ratio, set(ratio_periods), col_map)
        print(f"  재무비율: {len(ratio_data)}개 항목")

    wb_in.close()

    # 사업보고서 본문 데이터 (서술문 강화용)
    business_sections = None
    try:
        from 사업보고서_파싱 import fetch_business_sections
        # corp_code 조회 — _find_corp_info_by_name으로 일원화
        # (상장·정확매칭 우선 + 영한 약어 치환 + 동명 stale 엔트리 활성 공시 검증)
        corp_code, _corp_official_name = _find_corp_info_by_name(company_name)
        if corp_code:
            cur_year = chosen[0]
            prev_year = str(int(cur_year) - 1)
            print(f"  사업보고서 본문 조회 ({company_name}, {cur_year})...")
            business_sections = fetch_business_sections(corp_code, cur_year)
            if business_sections:
                n_sales = len(business_sections.get("sales_table", []))
                n_ov = len(business_sections.get("overview_lines", []))
                print(f"    매출실적 표 {n_sales}행, 개요 {n_ov}건")
                # 전기 사업보고서 top_orders 조회 (수주 변화 분석용)
                print(f"  전기 사업보고서 수주 조회 ({company_name}, {prev_year})...")
                from 사업보고서_파싱 import analyze_order_changes
                biz_prev = fetch_business_sections(corp_code, prev_year)
                top_orders_prev = biz_prev.get("top_orders", []) if biz_prev else []
                top_orders_cur = business_sections.get("top_orders", [])
                order_changes = analyze_order_changes(top_orders_cur, top_orders_prev)
                if order_changes:
                    business_sections["order_changes"] = order_changes
                    n_new = len(order_changes.get("new_projects", []))
                    n_inc = len(order_changes.get("increased", []))
                    n_dec = len(order_changes.get("decreased", []))
                    print(f"    수주 변화: 신규 {n_new}건, 잔액증가 {n_inc}건, 잔액감소 {n_dec}건")
            else:
                print(f"    추출 실패 (corp_code={corp_code})")
    except Exception as e:
        print(f"  사업보고서 본문 조회 실패: {e}")

    # 보고서 생성
    print(f"\n[4/4] 시공사분석 보고서 생성")
    wb_out = Workbook()

    # 시트1: 회사의 개요 — placeholder 시트 (시트8 처리 후 LLM으로 채움)
    ws1 = wb_out.active
    ws1.title = "1. 회사의 개요"
    ws1.cell(row=1, column=2, value="(1) 회사의 개요").font = TITLE_FONT
    ws1.cell(row=3, column=2, value=f"[{company_name} — 시트8 처리 후 LLM 호출 예정]").font = Font(color="999999", italic=True)

    # 시트2: 요약 재무상황 (시트4~9와 동일하게 개별 실패 격리)
    try:
        write_summary_financial(wb_out, company_name, bs_data, is_data, bs_periods, is_periods,
                                business_sections=business_sections)
        print(f"  시트2 요약재무: 재무상태표 {len(bs_data)}행 + 손익계산서 {len(is_data)}행")
    except Exception as e:
        print(f"  시트2 요약재무 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "2. 시공사 요약 재무상황" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("2. 시공사 요약 재무상황")
            ws_empty.cell(row=1, column=2, value="(2) 시공사의 요약 재무상황").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 시트3: 재무분석
    try:
        write_financial_ratios(wb_out, company_name, ratio_data, ratio_periods,
                                bs_data=bs_data, is_data=is_data,
                                bs_periods=bs_periods, is_periods=is_periods,
                                business_sections=business_sections)
        print(f"  시트3 재무비율: {len(ratio_data)}행")
    except Exception as e:
        print(f"  시트3 재무비율 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "3. 시공사의 재무분석" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("3. 시공사의 재무분석")
            ws_empty.cell(row=1, column=2, value="(3) 시공사의 재무분석").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 시트4: PEER 시공사 비교
    try:
        target_corp_code_for_peer = locals().get("corp_code")
        write_peer_comparison(wb_out, company_name, target_corp_code_for_peer, bs_periods)
        print("  시트4 PEER 비교: 완료")
    except Exception as e:
        print(f"  시트4 PEER 비교 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "4. PEER 시공사 비교" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("4. PEER 시공사 비교")
            ws_empty.cell(row=1, column=2, value="(4) PEER 시공사 비교").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 시트5: 매출구성 및 수주현황
    sales_data = None
    try:
        corp_code_for_sales = locals().get("corp_code")
        if corp_code_for_sales:
            from 사업보고서_파싱 import fetch_multi_period_sales
            q_map = {"1Q": "1Q", "2Q": "2Q", "3Q": "3Q", "4Q": "4Q"}
            quarter = q_map.get(chosen[1], chosen[1])
            print(f"  시트5 매출구성 데이터 조회 ({company_name}, {chosen[0]}년 {quarter})...")
            sales_data = fetch_multi_period_sales(corp_code_for_sales, chosen[0], quarter)
            if sales_data:
                n_seg = len(sales_data.get("segments", []))
                n_per = len(sales_data.get("periods", []))
                n_bl = sum(1 for b in sales_data.get("order_backlog", []) if b.get("value"))
                print(f"    부문 {n_seg}개, 기간 {n_per}개, 수주잔고 {n_bl}건")
            else:
                print("    매출구성 데이터 없음")
    except Exception as e:
        print(f"  시트5 매출구성 조회 실패: {e}")
        import traceback; traceback.print_exc()

    try:
        write_sheet5_sales_orders(wb_out, company_name, sales_data, chosen)
        print(f"  시트5 매출구성: {'완료' if sales_data else '빈 시트'}")
    except Exception as e:
        print(f"  시트5 매출구성 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "5. 매출구성 및 수주현황" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("5. 매출구성 및 수주현황")
            ws_empty.cell(row=1, column=2, value="(5) 매출구성 및 수주현황").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 시트6 + 시트7: 분기보고서 기준 한 번 fetch로 차입금 raw + PF 우발 raw 둘 다 받음
    period_sections = None
    period_rcept_no = None
    try:
        bb_data = None
        corp_code_for_bb = locals().get("corp_code")
        if corp_code_for_bb:
            from 사업보고서_파싱 import fetch_business_sections_by_period
            try:
                period_sections = fetch_business_sections_by_period(
                    corp_code_for_bb, chosen[0], chosen[1],
                    include_borrowings=True, include_contingencies=True)
                if period_sections:
                    bb_data = period_sections.get("borrowings_bonds")
                    period_rcept_no = period_sections.get("rcept_no")
            except Exception as e:
                print(f"  시트6 분기보고서 조회 실패: {e}")
        # 분기보고서 실패 시 사업보고서(연간) fallback
        if not bb_data and corp_code_for_bb:
            try:
                from 사업보고서_파싱 import fetch_business_sections as _fbs
                bs_sec = _fbs(corp_code_for_bb, chosen[0],
                              include_borrowings=True, include_contingencies=True)
                if bs_sec:
                    bb_data = bs_sec.get("borrowings_bonds")
                    if not period_sections:
                        period_sections = bs_sec
                        period_rcept_no = bs_sec.get("rcept_no")
            except Exception:
                pass
        bb_raw_meta = (period_sections or {}).get("borrowings_raw_meta") if period_sections else None
        write_sheet6_borrowings_bonds(wb_out, company_name, bb_data, chosen,
                                      raw_meta=bb_raw_meta)
        print(f"  시트6 차입금/사채: {'완료' if bb_data else '빈 시트'}")
    except Exception as e:
        print(f"  시트6 차입금/사채 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "6. 차입금 및 사채 내역" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("6. 차입금 및 사채 내역")
            ws_empty.cell(row=1, column=2, value="(6) 차입금 및 사채 내역").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 시트7: PF 우발부채 — 시트6와 동일 보고서의 raw 활용
    try:
        cont_data = None
        cont_raw = period_sections.get("contingencies_raw") if period_sections else None
        if cont_raw and period_rcept_no:
            cont_data = parse_contingencies_via_llm(cont_raw, rcept_no=period_rcept_no)
        write_sheet7_contingencies(wb_out, company_name, cont_data, chosen)
        if cont_raw is None:
            print(f"  시트7 PF 우발부채: PF 정보 없음")
        else:
            print(f"  시트7 PF 우발부채: {'완료' if cont_data else 'LLM 실패'}")
    except Exception as e:
        print(f"  시트7 PF 우발부채 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "7. PF 우발부채" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("7. PF 우발부채")
            ws_empty.cell(row=1, column=2, value="(7) PF 우발부채").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 시트8: 시공능력
    try:
        sheet8_corp_code = locals().get("corp_code")
        write_sheet8_construction_capability(wb_out, company_name, corp_code=sheet8_corp_code)
        print("  시트8 시공능력: 완료")
    except Exception as e:
        print(f"  시트8 시공능력 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "8. 시공능력" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("8. 시공능력")
            ws_empty.cell(row=1, column=2, value="(8) 시공능력").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 시트1: 회사의 개요 — 시트8 결과의 시평순위 + DART /api/company.json + 사업보고서 raw + LLM 웹검색
    try:
        from 사업보고서_파싱 import (
            fetch_company_basic_info,
            extract_sheet1_raw_sections,
            _download_report_html,
        )
        sheet1_corp_code = locals().get("corp_code")
        basic_info = fetch_company_basic_info(sheet1_corp_code) if sheet1_corp_code else None
        # raw 추출 (시트6 fetch에서 받은 rcept_no 활용)
        raw_sections = None
        if period_rcept_no:
            content = _download_report_html(period_rcept_no)
            if content:
                raw_sections = extract_sheet1_raw_sections(content)
        # 시평순위/평가액 추출 — find_company_in_shigong_sheets로 영한약어 매칭
        shigong_info = None
        try:
            all_sheets = load_shigong_all_sheets()
            # corp_cache를 함께 전달해야 corp_code 기반 정식명칭 매칭이 동작함
            entries = find_company_in_shigong_sheets(
                company_name, all_sheets, corp_code=sheet1_corp_code,
                corp_cache=_load_shigong_corp_cache()) if all_sheets else {}
            togeon_entry = entries.get("토건") if entries else None
            if togeon_entry:
                shigong_info = {
                    "rank": togeon_entry.get("rank"),
                    "toggun_amount": togeon_entry.get("total"),
                    "year": chosen[0],
                }
        except Exception as e:
            print(f"  시트1 시평 조회 실패: {e}")

        # 시트2 BS의 가장 최신 자본금(백만원) — 자본금 fallback용
        bs_capital_million = None
        try:
            cap_won = _get(bs_data, "자본금", chosen)
            if isinstance(cap_won, (int, float)) and cap_won > 0:
                bs_capital_million = round(cap_won / 1_000_000)
        except Exception:
            pass

        # LLM 호출 (raw가 있을 때만 — 비상장/SPC 등 raw 없으면 정형 데이터 fallback만)
        sheet1_data = None
        if raw_sections or basic_info:
            ctx = {
                "basic_info": basic_info,
                "shigong": shigong_info,
                "raw": raw_sections or {},
                "business_overview_lines": (
                    business_sections.get("overview_lines", [])[:30]
                    if business_sections else []
                ),
                "bs_capital_million": bs_capital_million,
            }
            sheet1_data = parse_sheet1_via_llm(ctx, company_name, chosen)

        write_sheet1_company_overview(wb_out, company_name, sheet1_data, chosen,
                                        basic_info=basic_info, shigong_info=shigong_info,
                                        bs_capital_million=bs_capital_million)
        print(f"  시트1 회사개요: {'완료(LLM)' if sheet1_data else '정형 fallback'}")
    except Exception as e:
        print(f"  시트1 회사개요 실패 (정형 fallback): {e}")
        import traceback; traceback.print_exc()
        try:
            write_sheet1_company_overview(wb_out, company_name, None, chosen)
        except Exception:
            # 최종 실패 — placeholder 문구("LLM 호출 예정")가 남지 않도록 교체
            try:
                ws_fail = (wb_out["1. 회사의 개요"]
                           if "1. 회사의 개요" in wb_out.sheetnames else ws1)
                ws_fail.cell(row=3, column=2,
                             value="(자동 생성 실패 — 수동 작성 필요)").font = Font(color="CC0000", italic=True)
            except Exception:
                pass

    # 시트9: 시공사 종합의견 — 시트1~8 데이터 종합 LLM hybrid
    try:
        sheet9_ctx = _build_sheet9_context(
            company_name, chosen,
            bs_data=bs_data, is_data=is_data, ratio_data=ratio_data,
            bs_periods=bs_periods, is_periods=is_periods, ratio_periods=ratio_periods,
            business_sections=business_sections,
            sales_data=locals().get("sales_data"),
            borrowings_data=locals().get("bb_data"),
            contingencies_data=locals().get("cont_data"),
            sheet1_data=locals().get("sheet1_data"),
            shigong_info=locals().get("shigong_info"),
        )
        sheet9_data = parse_sheet9_via_llm(sheet9_ctx, company_name, chosen)
        write_sheet9_overall_opinion(wb_out, company_name, sheet9_data, chosen)
        print(f"  시트9 종합의견: {'완료' if sheet9_data else '빈 시트'}")
    except Exception as e:
        print(f"  시트9 종합의견 실패 (빈 시트로 대체): {e}")
        import traceback; traceback.print_exc()
        if "9. 시공사 종합의견" not in wb_out.sheetnames:
            ws_empty = wb_out.create_sheet("9. 시공사 종합의견")
            ws_empty.cell(row=1, column=2, value="(9) 시공사 종합의견").font = TITLE_FONT
            ws_empty.cell(row=3, column=2, value="[생성 실패]").font = Font(color="999999", italic=True)

    # 저장
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filename = f"{company_name}_시공사분석.xlsx"
    for ch in ['/', '\\', ':', '*', '?', '"', '<', '>', '|']:
        filename = filename.replace(ch, '_')
    output_path = os.path.join(OUTPUT_DIR, filename)
    try:
        wb_out.save(output_path)
    except PermissionError:
        # 파일이 열려있으면 번호 붙여서 저장
        base, ext = os.path.splitext(filename)
        for i in range(1, 10):
            alt_path = os.path.join(OUTPUT_DIR, f"{base}_{i}{ext}")
            try:
                wb_out.save(alt_path)
                output_path = alt_path
                break
            except PermissionError:
                continue
        else:
            print("\n[오류] 파일 저장 실패 - 열려있는 엑셀 파일을 닫아주세요.")
            return
    print(f"\n✓ 완료: {output_path}")

    # 수식 캐시값 생성 (Excel COM 재계산·저장) — 시트4 PEER가 수식 기반이라
    # data_only=True로 읽는 후속 도구(word전환, cross-check)를 위해 필요
    _recalc_workbook_with_excel(output_path)


def _recalc_workbook_with_excel(path):
    """Excel COM으로 열어 재계산 후 저장 — 수식 셀에 캐시값 생성.
    Excel 미설치/실패 시 경고만 출력 (best-effort)."""
    try:
        import win32com.client
        import pythoncom
        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        try:
            wb = excel.Workbooks.Open(os.path.abspath(path))
            wb.Application.CalculateFullRebuild()
            wb.Save()
            wb.Close(SaveChanges=False)
            print("  수식 캐시값 생성 완료 (Excel 재계산)")
        finally:
            excel.Quit()
            pythoncom.CoUninitialize()
    except Exception as e:
        print(f"  [경고] Excel 재계산 실패({e}) — 파일을 Excel에서 한 번 열어 저장하면"
              f" 수식 값이 캐시되어 word전환 등 후속 도구가 값을 읽을 수 있습니다.")


if __name__ == "__main__":
    main()
