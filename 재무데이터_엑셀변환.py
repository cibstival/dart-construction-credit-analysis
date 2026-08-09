# -*- coding: utf-8 -*-
"""
한국 상장사 재무데이터 엑셀 변환기
- DART OpenAPI로 재무상태표/손익계산서/포괄손익계산서 조회
- 손익계산서는 표준양식 템플릿에 맞춰 생성
- account_id 기반 항목 통합으로 연도별 항목명 차이 자동 해결
"""
import sys
import os
import time
import copy
import urllib.request
import urllib.parse
import urllib.error
import json
import zipfile
import io
import xml.etree.ElementTree as ET
from collections import OrderedDict

if sys.platform == 'win32':
    sys.stdin.reconfigure(encoding='utf-8', errors='replace')
    sys.stdout.reconfigure(encoding='utf-8')

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter, column_index_from_string
except ImportError:
    print("openpyxl 설치 중...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter, column_index_from_string

# 어떤 경로에서 실행/임포트되더라도 config.py를 찾도록 보장
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from config import DART_API_KEY, SCRIPT_DIR  # 인증키는 환경변수/.env에서 로드
IS_TEMPLATE_PATH = os.path.join(SCRIPT_DIR, "templates", "손익계산서 표준양식.xlsx")
BS_TEMPLATE_PATH = os.path.join(SCRIPT_DIR, "templates", "재무상태표 표준양식.xlsx")
RATIO_TEMPLATE_PATH = os.path.join(SCRIPT_DIR, "templates", "재무비율 표준양식.xlsx")

REPRT_CODES = {
    "1Q": "11013",
    "2Q": "11012",
    "3Q": "11014",
    "4Q": "11011",
}

CORPCODE_CACHE = os.path.join(SCRIPT_DIR, "corpcode_cache.xml")

# 표준양식 열 순서 (역순: 최근→과거) — 공시 시차 반영, 최신 16개 분기 자동 생성
def _build_template_columns():
    """공시 시차를 반영하여 최신 공시 가능 분기부터 역순 16개 분기 생성.
    분기 종료 후 46일 경과 시 공시로 가정 (Q4 포함 모든 분기에 동일 적용).
    환경변수 FORCE_LATEST_PERIOD="YYYY_NQ"로 강제 지정 가능.

    예) 2026/4/15 실행 → ref=2/28 → Q4 전년 인식 = 2025 4Q
        2026/5/16 실행 → ref=3/31 → Q1 인식 = 2026 1Q
        2026/8/15 실행 → ref=6/30 → Q2 인식 = 2026 2Q
    """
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
        # 분기 종료 후 46일 경과 시 해당 분기 데이터 공시 가정 (Q4 포함 모든 분기 동일 적용)
        ref = today - timedelta(days=46)
        m, y = ref.month, ref.year
        if m <= 3:
            latest_year, latest_qi = y - 1, 3   # Q4 (12월 종료)
        elif m <= 6:
            latest_year, latest_qi = y, 0       # Q1 (3월 종료)
        elif m <= 9:
            latest_year, latest_qi = y, 1       # Q2 (6월 종료)
        else:
            latest_year, latest_qi = y, 2       # Q3 (9월 종료)
    # 최신 분기부터 역순 16개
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


def _period_header_label(yr, q):
    """TEMPLATE_COLUMNS의 (year, quarter)를 헤더 라벨로 변환. 4Q=연말(연간), 그 외=분기."""
    return f"{yr}년말" if q == "4Q" else f"{yr}년 {q[0]}분기"


def _write_dynamic_header(ws, header_row=1, start_col=3):
    """정적 템플릿 헤더를 TEMPLATE_COLUMNS 기준으로 동적 갱신.
    1Q 빌드 등 시점 변경 시 헤더 라벨이 데이터와 어긋나는 문제 방지."""
    for col_idx, (yr, q) in enumerate(TEMPLATE_COLUMNS):
        ws.cell(row=header_row, column=start_col + col_idx).value = _period_header_label(yr, q)

# ── 재무상태표 동적 생성용 상수 ──
# 대분류 판별 (ord 순서 탐색 시 섹션 전환 기준)
BS_SECTION_MARKERS = {
    "ifrs-full_CurrentAssets": "유동자산",
    "ifrs-full_NoncurrentAssets": "비유동자산",
    "ifrs-full_CurrentLiabilities": "유동부채",
    "ifrs-full_NoncurrentLiabilities": "비유동부채",
    "ifrs-full_Equity": "자본",
    "ifrs-full_EquityAttributableToOwnersOfParent": "자본",
}

# [섹션 헤더]로 표시할 항목 (대괄호 + 헤더 스타일)
BS_SECTION_HEADER_IDS = {
    "ifrs-full_CurrentAssets",
    "ifrs-full_NoncurrentAssets",
    "ifrs-full_CurrentLiabilities",
    "ifrs-full_NoncurrentLiabilities",
}

# 합계행으로 표시할 항목 (굵게, 합계 스타일)
BS_TOTAL_IDS = {
    "ifrs-full_Assets",
    "ifrs-full_Liabilities",
    "ifrs-full_Equity",
    "ifrs-full_EquityAndLiabilities",
}

# 매각예정 자산 → 유동자산으로 강제 분류
BS_HFS_ASSET_IDS = {
    "ifrs-full_NoncurrentAssetsOrDisposalGroupsClassifiedAsHeldForSaleOrAsHeldForDistributionToOwners",
}
BS_HFS_ASSET_NAMES = {"매각예정자산", "매각예정비유동자산", "매각예정처분집단의자산"}
# 매각예정 부채 → 유동부채로 강제 분류
BS_HFS_LIAB_IDS = {
    "ifrs-full_LiabilitiesIncludedInDisposalGroupsClassifiedAsHeldForSale",
}
BS_HFS_LIAB_NAMES = {"매각예정부채", "매각예정비유동부채", "매각예정처분집단의부채"}

# 자본 항목 강제 분류용 (account_id 또는 이름 패턴)
BS_EQUITY_FORCE_AIDS = {
    "ifrs-full_IssuedCapital", "ifrs-full_RetainedEarnings",
    "ifrs-full_AdditionalPaidinCapital", "ifrs-full_SharePremium",
    "ifrs-full_AccumulatedOtherComprehensiveIncome",
    "ifrs-full_NoncontrollingInterests",
    "ifrs-full_EquityAttributableToOwnersOfParent",
    "dart_ElementsOfOtherStockholdersEquity",
    "dart_CapitalSurplus",
}
BS_EQUITY_FORCE_NAMES = {"자본금", "이익잉여금", "기타불입자본", "기타포괄손익누계액",
                          "자본잉여금", "비지배지분", "지배기업 소유주지분",
                          "이익잉여금(결손금)", "기타자본구성요소", "기타자본",
                          "지배주주지분", "연결자본잉여금", "연결이익잉여금"}

# (현금및단기금융상품합계) 계산용 account_id / 이름
BS_CASH_IDS = {"ifrs-full_CashAndCashEquivalents"}
BS_DEPOSIT_IDS = {"ifrs-full_ShorttermDepositsNotClassifiedAsCashEquivalents",
                  "dart_ShortTermFinancialInstruments",
                  "ifrs-full_OtherCurrentFinancialAssets",
                  "dart_ShortTermDepositsNotClassifiedAsCashEquivalents"}
BS_DEPOSIT_NAMES = {"단기금융상품", "단기금융자산", "단기금융상품자산"}

# ── BS account_id 별칭(alias) 매핑 ──
# 같은 개념의 항목이 기간별로 다른 account_id로 공시되는 경우 병합
# { 변경된_id → 원래_id } (원래_id가 canonical)
BS_AID_ALIASES = {
    # 매출채권 (유동): 통합 → 매출채권 단독
    "ifrs-full_CurrentTradeReceivables": "ifrs-full_TradeAndOtherCurrentReceivables",
    # 매출채권 (비유동)
    "ifrs-full_NoncurrentTradeReceivables": "dart_LongTermTradeAndOtherNonCurrentReceivablesGross",
    # 미청구공사: Net 접미사 추가
    "dart_ShortTermDueFromCustomersForContractWorkNet": "dart_ShortTermDueFromCustomersForContractWork",
    # 매입채무 (유동): 통합 → 공급자 전용 — DISABLED (외상매입금과 매입채무는 서로 다른 개념이며,
    # 병합 시 값 손실 발생. 현대건설 2025 1Q 회귀 원인)
    # "ifrs-full_TradeAndOtherCurrentPayablesToTradeSuppliers": "ifrs-full_TradeAndOtherCurrentPayables",
    # 매입채무 (비유동)
    "ifrs-full_NoncurrentPayablesToTradeSuppliers": "dart_LongTermTradeAndOtherNonCurrentPayables",
    # 초과청구공사: Net 접미사
    "dart_ShortTermExcessOfBillingOverConstructionNet": "dart_ShortTermExcessOfBillingOverConstruction",
}

# ── BS 엄브렐라(umbrella) account_id: 하위 항목들의 합계 성격 ──
# 이 계정은 기간에 따라 leaf(단일 항목) 또는 subtotal(하위 항목 합계)로 보고됨.
# 검증 시 실제 sum이 header를 초과하는 만큼과 정확히 일치하면 해당 기간에 한해 제외.
BS_UMBRELLA_IDS = {
    "ifrs-full_TradeAndOtherCurrentReceivables",       # 매출채권 및 기타 유동채권
    "ifrs-full_TradeAndOtherCurrentPayables",          # 매입채무 및 기타 유동채무
    "ifrs-full_TradeAndOtherNoncurrentReceivables",    # 매출채권 및 기타 비유동채권
    "ifrs-full_TradeAndOtherNoncurrentPayables",       # 매입채무 및 기타 비유동채무
    "dart_LongTermTradeAndOtherNonCurrentReceivablesGross",
    "dart_LongTermTradeAndOtherNonCurrentPayables",
}

# BS 이름 별칭 매핑 (섹션 포함 이름 기준, 같은 개념이 다른 이름으로 변경된 경우)
# { "섹션:변경된이름" → "섹션:원래이름" }
BS_NAME_ALIASES = {
    "유동자산:미청구공사": "유동자산:단기미청구공사",
    "유동자산:매출채권": "유동자산:매출채권및기타유동채권",
    "유동자산:기타자산": "유동자산:기타유동자산",
    "비유동자산:기타자산": "비유동자산:기타비유동자산",
    "유동부채:매입채무": "유동부채:매입채무및기타유동채무",
    "유동부채:기타부채": "유동부채:기타유동부채",
    "비유동부채:매입채무": "비유동부채:장기매입채무및기타비유동채무",
    "비유동부채:기타부채": "비유동부채:기타비유동부채",
}

# ── 금융회사 손익계산서 표준양식 행 매핑 ──
FIN_TEMPLATE_ROWS = {
    2:  {"type": "account", "ids": ["ifrs-full_Revenue"]},                                # 영업수익
    3:  {"type": "account", "ids": ["ifrs-full_FeeAndCommissionIncome"]},                  # 수수료수익
    4:  {"type": "account", "ids": ["ifrs-full_RevenueFromInterest",
                                     "ifrs-full_InterestRevenue"]},                        # 이자수익
    5:  {"type": "account", "ids": ["dart_GainFromFinancialInstrumentsAtFairValueThroughProf",
                                     "dart_GainLossFromFinancialInstrumentsAtFairValueThroughProfitOrLoss"]},  # 당기손익-공정가치측정금융상품관련이익 (또는 순손익)
    6:  {"type": "account", "ids": ["dart_GainFromFinancialInstrumentsAtFairValueThroughOthe",
                                     "dart_GainLossFromFinancialInstrumentsAtFairValueThroughOtherComprehen"]},  # 기타포괄손익-공정가치측정금융상품관련이익 (또는 순손익)
    7:  {"type": "account", "ids": ["ifrs-full_OtherFinanceIncome"]},                      # 금융상품 관련 기타수익
    8:  {"type": "account", "ids": ["dart_GainFromDerivatives"]},                          # 파생상품관련수익
    9:  {"type": "account", "ids": ["ifrs-full_ForeignExchangeGain"]},                     # 외환거래수익
    10: {"type": "account", "ids": ["dart_ProfitsOfAssociatesAndJointVenturesAccountedForUsi"]},  # 지분법이익
    11: {"type": "account", "ids": ["dart_OtherOperatingIncome"]},                         # 기타수익
    12: {"type": "account", "ids": ["ifrs-full_FeeAndCommissionExpense"]},                 # 수수료비용
    13: {"type": "account", "ids": ["ifrs-full_InterestExpense"]},                         # 이자비용
    14: {"type": "account", "ids": ["dart_LossFromFinancialInstrumentsAtFairValueThroughProf"]},  # 당기손익-공정가치측정금융상품관련손실
    15: {"type": "account", "ids": ["dart_LossFromFinancialInstrumentsAtFairValueThroughOthe"]},  # 기타포괄손익-공정가치측정금융상품관련손실
    16: {"type": "account", "ids": ["ifrs-full_OtherFinanceCost"]},                        # 금융상품 관련 기타비용
    17: {"type": "account", "ids": ["dart_LossesFromDerivatives"]},                        # 파생상품관련비용
    18: {"type": "account", "ids": ["ifrs-full_ForeignExchangeLoss"]},                     # 외환거래비용
    19: {"type": "account", "ids": ["dart_LossesOfAssociatesAndJointVenturesAccountedForUsin"]},  # 지분법손실
    20: {"type": "account", "ids": ["dart_OtherOperatingExpense"]},                        # 기타비용
    21: {"type": "account", "ids": ["ifrs-full_SellingGeneralAndAdministrativeExpense"]},   # 판매 및 일반관리비
    22: {"type": "account", "ids": ["dart_NonOperatingIncome"]},                           # 영업외수익
    23: {"type": "account", "ids": ["dart_NonOperatingExpense"]},                          # 영업외비용
    24: {"type": "account", "ids": ["ifrs-full_ProfitLossBeforeTax"]},                     # 법인세차감전이익
    25: {"type": "account", "ids": ["ifrs-full_IncomeTaxExpenseContinuingOperations"]},     # 법인세비용
    26: {"type": "account", "ids": ["ifrs-full_ProfitLoss"]},                              # 당기순이익
}

# ── 일반회사 손익계산서 표준양식 행 매핑 ──
# account_id 접두사로 매핑 (DART에서 회사마다 접미사가 다를 수 있음)
TEMPLATE_ROWS = {
    2:  {"type": "account", "ids": ["ifrs-full_Revenue"]},                          # 매출액
    3:  {"type": "account", "ids": ["ifrs-full_CostOfSales"]},                      # 매출원가
    4:  {"type": "calc",    "formula": "cost_ratio"},                                # 매출원가율
    5:  {"type": "account", "ids": ["ifrs-full_GrossProfit"]},                       # 매출총이익
    6:  {"type": "account", "ids": ["dart_TotalSellingGeneralAdministrativeExpenses",
                                     "ifrs-full_SellingGeneralAndAdministrativeExpense"]},  # 판매및관리비
    7:  {"type": "calc",    "formula": "sga_ratio"},                                 # 판관비율
    8:  {"type": "account", "ids": ["dart_OperatingIncomeLoss",
                                     "ifrs-full_ProfitLossFromOperatingActivities"]},  # 영업이익
    9:  {"type": "calc",    "formula": "non_op_income"},                             # 영업외수익
    10: {"type": "calc",    "formula": "non_op_expense"},                            # 영업외비용
    11: {"type": "account", "ids": ["ifrs-full_FinanceCosts",
                                     "ifrs-full_InterestExpense",
                                     "ifrs-full_InterestPaidClassifiedAsFinancingActivities"]},  # (금융비용)
    12: {"type": "account", "ids": ["ifrs-full_ShareOfProfitLossOfAssociatesAndJointVenturesAccountedForUsingEquityMethod",
                                     "-표준계정코드 미사용-_지분법이익"]},                # 지분법손익
    13: {"type": "account", "ids": ["ifrs-full_ProfitLossBeforeTax"]},               # 세전계속사업손익
    14: {"type": "account", "ids": ["ifrs-full_ProfitLoss"]},                        # 당기순이익
    15: {"type": "calc",    "formula": "depreciation"},                               # 감가상각비
    16: {"type": "calc",    "formula": "ebitda"},                                    # EBITDA
}


# 비표준 계정코드("-표준계정코드 미사용-") 항목의 이름 → 표준 account_id 역매핑
# 별도 기준 회사 등에서 IS/CIS 항목이 비표준 ID로 태깅된 경우 대응
_NONSTANDARD_NAME_TO_AID = {
    "매출액": "ifrs-full_Revenue",
    "수익(매출액)": "ifrs-full_Revenue",
    "매출원가": "ifrs-full_CostOfSales",
    "매출총이익": "ifrs-full_GrossProfit",
    "매출총이익(손실)": "ifrs-full_GrossProfit",
    "판매비와관리비": "dart_TotalSellingGeneralAdministrativeExpenses",
    "판매비와일반관리비": "dart_TotalSellingGeneralAdministrativeExpenses",
    "영업이익": "dart_OperatingIncomeLoss",
    "영업이익(손실)": "dart_OperatingIncomeLoss",
    "금융수익": "ifrs-full_FinanceIncome",
    "금융비용": "ifrs-full_FinanceCosts",
    "금융원가": "ifrs-full_FinanceCosts",
    "기타수익": "dart_OtherGains",
    "기타이익": "dart_OtherGains",
    "기타비용": "dart_OtherLosses",
    "기타손실": "dart_OtherLosses",
    "법인세비용": "ifrs-full_IncomeTaxExpenseContinuingOperations",
    "법인세비용(이익)": "ifrs-full_IncomeTaxExpenseContinuingOperations",
    "당기순이익": "ifrs-full_ProfitLoss",
    "당기순이익(손실)": "ifrs-full_ProfitLoss",
    "법인세비용차감전순이익": "ifrs-full_ProfitLossBeforeTax",
    "법인세비용차감전순이익(손실)": "ifrs-full_ProfitLossBeforeTax",
}

# ──────────────────────────────────────────────
# DART API
# ──────────────────────────────────────────────
def load_corp_codes():
    if os.path.exists(CORPCODE_CACHE):
        age_days = (time.time() - os.path.getmtime(CORPCODE_CACHE)) / 86400
        if age_days > 30:
            print(f"  [안내] corpcode_cache.xml이 {int(age_days)}일 경과 — "
                  f"최신 기업코드 반영이 필요하면 캐시 파일 삭제 후 재실행하세요.")
    if not os.path.exists(CORPCODE_CACHE):
        print("DART 기업코드 다운로드 중...")
        url = f"https://opendart.fss.or.kr/api/corpCode.xml?crtfc_key={DART_API_KEY}"
        with urllib.request.urlopen(url, timeout=60) as resp:
            zdata = resp.read()
        with zipfile.ZipFile(io.BytesIO(zdata)) as zf:
            with zf.open("CORPCODE.xml") as f:
                with open(CORPCODE_CACHE, "wb") as out:
                    out.write(f.read())
        print("기업코드 캐시 저장 완료")

    tree = ET.parse(CORPCODE_CACHE)
    root = tree.getroot()
    corps = {}
    for item in root.findall("list"):
        name = item.findtext("corp_name", "")
        code = item.findtext("corp_code", "")
        stock = item.findtext("stock_code", "").strip()
        if name and code:
            corps[name] = {"corp_code": code, "stock_code": stock}
    return corps


def _normalize_name(s):
    """영문 ↔ 한글 약어 정규화 (DL ↔ 디엘, SK ↔ 에스케이, LG ↔ 엘지 등)"""
    rules = [
        ("DL", "디엘"), ("SK", "에스케이"), ("LG", "엘지"),
        ("KT", "케이티"), ("GS", "지에스"), ("LS", "엘에스"),
        ("CJ", "씨제이"), ("HD", "에이치디"),
    ]
    out = s
    for eng, kor in rules:
        out = out.replace(eng, kor)
    return out


def find_corp_code(corps, company_name):
    if company_name in corps:
        info = corps[company_name]
        print(f"  → {company_name} ({info['stock_code']})")
        return company_name, info

    matches = [(n, v) for n, v in corps.items()
               if company_name in n and v["stock_code"]]
    if not matches:
        matches = [(n, v) for n, v in corps.items() if company_name in n]

    # 영한 약어 변환 후 재시도 (DL건설 → 디엘건설)
    if not matches:
        normalized = _normalize_name(company_name)
        if normalized != company_name:
            if normalized in corps:
                info = corps[normalized]
                print(f"  → {normalized} ({info['stock_code']})")
                return normalized, info
            matches = [(n, v) for n, v in corps.items()
                       if normalized in n and v["stock_code"]]

    if not matches:
        return None, None
    if len(matches) == 1:
        print(f"  → {matches[0][0]} ({matches[0][1]['stock_code']})")
        return matches[0][0], matches[0][1]

    print(f"\n검색 결과 ({len(matches)}건):")
    for i, (n, v) in enumerate(matches[:20], 1):
        print(f"  {i}. {n} ({v['stock_code'] or '비상장'})")
    try:
        choice = int(input("번호를 선택하세요: ")) - 1
        if 0 <= choice < len(matches):
            return matches[choice][0], matches[choice][1]
    except (EOFError, OSError):
        # 비대화형(헤드리스) 실행: 첫 번째 후보 자동 선택
        print(f"  [경고] 대화형 입력 불가 → 첫 번째 후보 자동 선택: "
              f"{matches[0][0]} ({matches[0][1]['stock_code'] or '비상장'})")
        return matches[0][0], matches[0][1]
    except ValueError:
        pass
    return None, None


def dart_api_call(endpoint, max_retries=3, **params):
    params["crtfc_key"] = DART_API_KEY
    query = urllib.parse.urlencode(params)
    url = f"https://opendart.fss.or.kr/api/{endpoint}.json?{query}"

    last_err = None
    for attempt in range(max_retries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=30) as resp:
                raw = resp.read()
        except urllib.error.HTTPError as e:
            if e.code >= 500:
                # 서버 오류 → 백오프 후 재시도
                last_err = e
                time.sleep(2 + attempt * 2)
                continue
            raise
        except (urllib.error.URLError, TimeoutError) as e:
            # 네트워크/타임아웃 → 백오프 후 재시도
            last_err = e
            time.sleep(2 + attempt * 2)
            continue
        if raw[:1] == b"{":
            return json.loads(raw.decode("utf-8"))
        last_err = Exception("비JSON 응답 (호출 제한 가능성)")
        time.sleep(2 + attempt * 2)

    raise Exception(f"API 호출 실패 (재시도 {max_retries}회 초과): {last_err}")


def _download_xbrl(corp_code, year, quarter):
    """XBRL ZIP 다운로드 후 메인 .xbrl 파일 텍스트 반환. 실패 시 None."""
    REPORT_KEYWORDS = {
        "4Q": "사업보고서", "2Q": "반기보고서",
        "1Q": "분기보고서", "3Q": "분기보고서",
    }
    REPORT_MONTH = {"4Q": f"{year}.12", "3Q": f"{year}.09", "2Q": f"{year}.06", "1Q": f"{year}.03"}
    keyword = REPORT_KEYWORDS[quarter]
    month_str = REPORT_MONTH[quarter]

    try:
        bgn = f"{year}0101"
        end = f"{int(year)+1}0401"
        data = dart_api_call("list", corp_code=corp_code, bgn_de=bgn, end_de=end,
                             pblntf_ty="A", page_count=30)
        if data.get("status") != "000":
            return None
        rcept_no = None
        for item in data.get("list", []):
            rpt = item.get("report_nm", "")
            if keyword in rpt and month_str in rpt and "정정" not in rpt:
                rcept_no = item["rcept_no"]
                break
        if not rcept_no:
            return None
    except Exception:
        return None

    try:
        url = f"https://opendart.fss.or.kr/api/fnlttXbrl.xml?crtfc_key={DART_API_KEY}&rcept_no={rcept_no}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=30) as resp:
            zip_data = resp.read()
        if zip_data[:2] != b"PK":
            return None
        zf = zipfile.ZipFile(io.BytesIO(zip_data))
    except Exception:
        return None

    xbrl_file = None
    for name in zf.namelist():
        if name.endswith(".xbrl"):
            xbrl_file = name
            break
    if not xbrl_file:
        return None

    try:
        with zf.open(xbrl_file) as f:
            return f.read().decode("utf-8")
    except Exception:
        return None


def _parse_xbrl_depreciation(xbrl, ctx_list):
    """XBRL 텍스트에서 감가상각비 파싱. 반환: {"total": 금액} 또는 None."""
    import re

    COMBINED_TAGS = [
        "ifrs-full:AdjustmentsForDepreciationAndAmortisationExpense",
        "ifrs-full:DepreciationAndAmortisationExpense",
    ]
    TANGIBLE_TAGS = [
        "ifrs-full:AdjustmentsForDepreciationExpense",
        "dart:AdjustmentsForDepreciationExpense",
    ]
    INTANGIBLE_TAGS = [
        "ifrs-full:AdjustmentsForAmortisationExpense",
        "dart:AdjustmentsForAmortisationExpense",
    ]
    # Last-resort fallback: 합산 태그/개별 Adjustments 태그 + ROU + INV + entity 모두 없을 때만 사용
    # (동부건설 2025 케이스 — `Adjustments` 접두사 없는 태그로만 보고하는 회사)
    TANGIBLE_FALLBACK_TAGS = ["ifrs-full:DepreciationExpense"]
    INTANGIBLE_FALLBACK_TAGS = ["ifrs-full:AmortisationExpense"]
    # 사용권자산 감가상각비 (CF 조정 항목만)
    # NOTE: ifrs-full:DepreciationRightofuseAssets는 BS/IS의 사용권자산 감가상각이라
    #       CF 조정으로 사용 시 합산태그와 이중 카운트 발생 → 제거
    ROU_TAGS = [
        "dart:AdjustmentsForDepreciationRightofuseAssets",
    ]
    INV_TAGS = [
        "dart:AdjustmentsForDepreciationInvestmentProperty",
    ]

    ACCUM_DEPR_AXIS = "CarryingAmountAccumulatedDepreciationAmortisationAndImpairmentAndGrossCarryingAmountAxis"

    def find_max(tags, ctx_prefix, consolidated_only=True, exclude_accum=False):
        """태그 목록에서 최대값 반환 (총액 = 세그먼트 합보다 항상 크거나 같음)"""
        for tag in tags:
            if consolidated_only:
                pattern = rf'<{re.escape(tag)}\s+[^>]*contextRef="({ctx_prefix}[^"]*ConsolidatedMember[^"]*)"[^>]*>([\d]+)<'
            else:
                pattern = rf'<{re.escape(tag)}\s+[^>]*contextRef="({ctx_prefix}[^"]*)"[^>]*>([\d]+)<'
            matches = re.findall(pattern, xbrl)
            if exclude_accum:
                # 누계액/취득원가 axis context 제외. 단 dart_ReportedAmountMember(보고금액)는
                # 일부 생성기(DL이앤씨 등)가 CF 조정항목에도 동일 axis를 붙이는 편차라
                # 제외하면 정상 CF 조정값을 버리고 오염된 fallback 태그로 빠짐 → 예외 허용
                matches = [(c, v) for c, v in matches
                           if ACCUM_DEPR_AXIS not in c or "ReportedAmountMember" in c]
            if matches:
                return max(int(m[1]) for m in matches)
        return None

    for ctx_prefix in ctx_list:
        total = 0
        found = False

        for consolidated_only in [True, False]:
            # 1) Adjustments 합산태그 (CF 간접법 전체 감가상각 조정 — 모든 감가상각/상각 포함)
            # ConsolidatedMember 매칭 시: axis 제한 없음 (연결 CF 총액 신뢰)
            # 느슨한 매칭(별도 등) 시: 누계액 제외 (SeparateMember+AccumAxis 오인 방지)
            adj_combined = find_max(COMBINED_TAGS[:1], ctx_prefix, consolidated_only,
                                    exclude_accum=(not consolidated_only))
            if adj_combined:
                # 합산태그 매칭 → final. ROU/INV 추가 안 함 (이미 포함)
                total += adj_combined
                found = True
            else:
                # 2) 비Adjustments 합산태그 (exclude_accum: 누계액 제외)
                nonadj_combined = find_max(COMBINED_TAGS[1:], ctx_prefix, consolidated_only, exclude_accum=True)
                if nonadj_combined:
                    # 합산태그 매칭 → final. ROU/INV 추가 안 함 (이미 포함)
                    total += nonadj_combined
                    found = True
                else:
                    # 3) 개별 유형 + 무형 + ROU + 투자부동산 + entity 합산
                    # 이 경로에서만 ROU/INV 추가 (합산태그 없을 때)
                    tangible = find_max(TANGIBLE_TAGS, ctx_prefix, consolidated_only, exclude_accum=True)
                    intangible = find_max(INTANGIBLE_TAGS, ctx_prefix, consolidated_only, exclude_accum=True)
                    if tangible:
                        total += tangible
                        found = True
                    if intangible:
                        total += intangible
                        found = True

                    rou = find_max(ROU_TAGS, ctx_prefix, consolidated_only, exclude_accum=True)
                    if rou:
                        total += rou
                        found = True

                    inv = find_max(INV_TAGS, ctx_prefix, consolidated_only, exclude_accum=True)
                    if inv:
                        total += inv
                        found = True

                    entity_pattern = rf'<(entity[^:\s]*:AdjustmentFor[^>\s]*(?:Depreciation|Amortisation)[^>\s]*CashFlow[^>\s]*)\s+[^>]*contextRef="({ctx_prefix}[^"]*{"ConsolidatedMember" if consolidated_only else ""}[^"]*)"[^>]*>([\d]+)<'
                    entity_m = re.findall(entity_pattern, xbrl, re.IGNORECASE)
                    if entity_m:
                        total += int(entity_m[0][2])
                        found = True

                    # Last-resort fallback: 위 태그들 모두 매칭 실패 시에만
                    # (동부건설 케이스 — ifrs-full:DepreciationExpense / AmortisationExpense 사용)
                    if not found:
                        tangible_fb = find_max(TANGIBLE_FALLBACK_TAGS, ctx_prefix, consolidated_only, exclude_accum=True)
                        intangible_fb = find_max(INTANGIBLE_FALLBACK_TAGS, ctx_prefix, consolidated_only, exclude_accum=True)
                        if tangible_fb:
                            total += tangible_fb
                            found = True
                        if intangible_fb:
                            total += intangible_fb
                            found = True

            if found:
                return {"total": total}

    return None


# 감가상각비 구성요소 XBRL 태그 매핑 (EBITDA 근거 시트용)
# 각 항목: (표시라벨, [우선순위 태그 후보])
# CF 간접법 조정항목 기준. ConsolidatedMember + 누계액 axis 제외 후 최대값 채택.
DEPRECIATION_COMPONENT_TAGS = [
    ("유형자산감가상각비", [
        "ifrs-full:DepreciationPropertyPlantAndEquipment",
        "ifrs-full:AdjustmentsForDepreciationExpense",
        "dart:AdjustmentsForDepreciationExpense",
    ]),
    ("무형자산상각비", [
        "ifrs-full:AmortisationIntangibleAssetsOtherThanGoodwill",
        "ifrs-full:AmortisationExpense",
        "ifrs-full:AdjustmentsForAmortisationExpense",
        "dart:AdjustmentsForAmortisationExpense",
    ]),
    ("사용권자산감가상각비", [
        "ifrs-full:DepreciationRightofuseAssets",
        "dart:AdjustmentsForDepreciationRightofuseAssets",
    ]),
    ("투자부동산감가상각비", [
        "ifrs-full:DepreciationInvestmentProperty",
        "dart:AdjustmentsForDepreciationInvestmentProperty",
    ]),
]


def _parse_xbrl_depreciation_components(xbrl, ctx_list):
    """XBRL에서 감가상각비 구성요소별(유형/무형/사용권/투자부동산) 추출.
    반환: [{"label", "value"(원), "tag"}] — 값이 잡힌 항목만. 없으면 빈 리스트.
    _parse_xbrl_depreciation(총액)과 별개의 근거 표시용. 기존 총액 로직은 미변경."""
    import re

    ACCUM_DEPR_AXIS = ("CarryingAmountAccumulatedDepreciationAmortisationAndImpairment"
                       "AndGrossCarryingAmountAxis")

    def find_max_tag(tags, ctx_prefix):
        for tag in tags:
            pattern = (rf'<{re.escape(tag)}\s+[^>]*contextRef='
                       rf'"({ctx_prefix}[^"]*ConsolidatedMember[^"]*)"[^>]*>([\d]+)<')
            matches = [(c, v) for c, v in re.findall(pattern, xbrl)
                       if ACCUM_DEPR_AXIS not in c]
            if matches:
                return max(int(v) for _, v in matches), tag
        return None, None

    for ctx_prefix in ctx_list:
        comps = []
        for label, tags in DEPRECIATION_COMPONENT_TAGS:
            val, tag = find_max_tag(tags, ctx_prefix)
            if val:
                comps.append({"label": label, "value": val, "tag": tag})
        if comps:
            return comps
    return []


def fetch_xbrl_depreciation(corp_code, year, quarter="4Q"):
    """
    XBRL 원본에서 감가상각비 추출 (사업보고서/분기보고서).
    1차: 해당 연도 보고서의 CFY context
    2차: 다음 연도 동일분기 보고서의 PFY context (전기비교 데이터)
    반환: {"total": 금액} 또는 None
    """
    # context 패턴: 분기별로 다름
    CTX_SUFFIXES = {
        "4Q": ["dFY"],
        "3Q": ["dTQA", "dQ3"],
        "2Q": ["dHY", "dH1", "dHYA"],
        "1Q": ["dFQA", "dQ1", "dTQA"],
    }
    suffixes = CTX_SUFFIXES[quarter]

    # 1차: 해당 연도 보고서 CFY context
    xbrl = _download_xbrl(corp_code, year, quarter)
    if xbrl:
        ctx_list = [f"CFY{year}{s}" for s in suffixes]
        result = _parse_xbrl_depreciation(xbrl, ctx_list)
        if result:
            # 근거 시트용 구성요소 추가 (additive — 기존 호출부는 ["total"]만 사용)
            result["components"] = _parse_xbrl_depreciation_components(xbrl, ctx_list)
            return result

    # 2차: 다음 연도 동일분기 보고서의 PFY context (전기비교 데이터)
    next_year = str(int(year) + 1)
    xbrl_next = _download_xbrl(corp_code, next_year, quarter)
    if xbrl_next:
        pfy_ctx_list = [f"PFY{year}{s}" for s in suffixes]
        result = _parse_xbrl_depreciation(xbrl_next, pfy_ctx_list)
        if result:
            result["components"] = _parse_xbrl_depreciation_components(xbrl_next, pfy_ctx_list)
            return result

    return None


def _fetch_report_rcept_no(corp_code, year, quarter):
    """보고서 접수번호 조회."""
    REPORT_KEYWORDS = {
        "4Q": "사업보고서", "2Q": "반기보고서",
        "1Q": "분기보고서", "3Q": "분기보고서",
    }
    REPORT_MONTH = {"4Q": f"{year}.12", "3Q": f"{year}.09", "2Q": f"{year}.06", "1Q": f"{year}.03"}
    keyword = REPORT_KEYWORDS[quarter]
    month_str = REPORT_MONTH[quarter]
    try:
        bgn = f"{year}0101"
        end = f"{int(year)+1}0401"
        data = dart_api_call("list", corp_code=corp_code, bgn_de=bgn, end_de=end,
                             pblntf_ty="A", page_count=30)
        if data.get("status") != "000":
            return None
        for item in data.get("list", []):
            rpt = item.get("report_nm", "")
            if keyword in rpt and month_str in rpt and "정정" not in rpt:
                return item["rcept_no"]
    except Exception:
        pass
    return None


def fetch_html_depreciation(corp_code, year, quarter="4Q"):
    """
    3차 fallback: 사업보고서/분기보고서 HTML 본문에서 감가상각비 추출.
    CF 주석의 조정항목 테이블에서 '감가상각비' 행의 당기 금액을 파싱.
    반환: {"total": 금액(원)} 또는 None
    """
    import re

    rcept_no = _fetch_report_rcept_no(corp_code, year, quarter)
    if not rcept_no:
        return None

    # 보고서 HTML 다운로드
    try:
        url = f"https://opendart.fss.or.kr/api/document.xml?crtfc_key={DART_API_KEY}&rcept_no={rcept_no}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=30) as resp:
            zip_data = resp.read()
        if zip_data[:2] != b"PK":
            return None
        zf = zipfile.ZipFile(io.BytesIO(zip_data))
    except Exception:
        return None

    # CF 주석 조정항목에서 감가상각/무형자산상각/사용권자산상각 계열 합산
    # (대손상각비·사채할인발행차금상각·현재가치할인차금상각·주식보상비용상각 등 배제)
    # 회사마다 구성이 다름: 감가상각비 1줄 / 유형+투자부동산+사용권+무형 분리 등
    # 주석 파일(_007XX) 중 최대값 우선 (연결 ≥ 별도), 없으면 메인파일
    HTML_DEP_ABS_CAP = 10 * 10**12  # 단위 추정 시 절대 상한 10조원 (1000배 오추정 방지)

    # 당기/전기 계열 기간 마커 (예: "당분기", "전분기", "당반기(단위: 백만원)")
    _PERIOD_MARKER_RE = re.compile(r"^(당|전)\s*(분|반)?\s*기(\s*[\(（].*)?$")

    def _classify_marker(line):
        mm = _PERIOD_MARKER_RE.match(line.strip())
        if not mm:
            return None
        return "cur" if mm.group(1) == "당" else "prev"

    def _collect_dep_rows(lines):
        """라인 목록에서 당기 구간의 상각비 행만 합산.
        마커 상태 추적: 전기(전분기) 마커 아래의 행은 수집하지 않음.
        키워드가 표 머리글인 경우(당기 표가 뒤따름)와, 마커 없는 구형 문서 모두 대응.
        당분기/전분기 마커가 나란히 등장하는 '열 머리글' 비교표(예: SK에코플랜트
        "구분|당분기|전분기" 형식)는 컬럼 모드로 취급 — 행의 첫 숫자가 당기 열이므로
        기존 첫 숫자 추출 로직 그대로 수집하되 전분기 열 머리글로 수집을 중단하지 않음.
        반환 (total, found_any)."""
        total = 0
        found_any = False
        period = None  # None(마커 미등장) | "cur" | "prev"
        last_marker_i = None
        for i, line in enumerate(lines):
            marker = _classify_marker(line)
            if marker:
                if (marker == "prev" and period == "cur" and not found_any and
                        last_marker_i is not None and i - last_marker_i <= 2):
                    # 당기 마커 직후(2줄 이내) 전기 마커 → 열 머리글 비교표.
                    # 행은 [라벨|당기|전기] 구조이므로 당기 구간으로 계속 수집.
                    last_marker_i = i
                    continue
                if found_any and marker == "prev":
                    break  # 당기 표 수집 완료 후 전기 표 시작 → 종료
                period = marker
                last_marker_i = i
                continue
            ln = line.replace(" ", "")
            if period == "prev":
                continue  # 전기 표 구간은 수집 금지
            # 감가상각/무형자산상각/사용권자산상각 계열만 수집
            # (판관비 주석 등 다른 표 유입 방지: ", 판관비" 형태 라벨 제외)
            if ("상각비" in ln and "대손" not in ln and "판관비" not in ln and
                    ("감가상각" in ln or "무형자산상각" in ln or "사용권자산상각" in ln)):
                for j in range(i + 1, min(i + 5, len(lines))):
                    cell = lines[j].strip()
                    num_m = re.match(r"^[(\s]*([\d,]+)[)\s]*$", cell)
                    if num_m:
                        val = int(num_m.group(1).replace(",", ""))
                        if cell.startswith("("):
                            val = -val
                        total += val
                        found_any = True
                        break
                    if cell == "-":
                        found_any = True
                        break
            # 조정 섹션 끝 감지 (자산부채변동/영업창출현금 소계/계 행)
            if found_any and ("자산" in line and "부채" in line and "변동" in line):
                break
            if found_any and "영업" in ln and "창출" in ln and "현금" in ln:
                break
            if found_any and i > 5 and ln in ("계", "합계", "총계"):
                break
        return total, found_any

    _TAG_RE = re.compile(r"<[^>]+>")

    def _forward_marker(content, entry_pos, span=3000, max_lines=8):
        """앵커 직후 텍스트의 첫 당기/전기 마커 탐지 (표 시작 라벨 케이스).
        표 제목 바로 뒤에 그 표의 기간 마커가 오는 구조에서, 후방 탐색이 직전
        주석의 전분기 표 마커를 보고 오판하는 문제(대우건설 CF주석 skip)를 방지.
        max_lines 내 미발견 시 None."""
        fwd = content[entry_pos:entry_pos + span]
        lines = [l.strip() for l in _TAG_RE.sub("\n", fwd).split("\n") if l.strip()]
        for line in lines[:max_lines]:
            mk = _classify_marker(line)
            if mk:
                return mk
        return None

    def _entry_period(content, entry_pos):
        """이 표(앵커)의 기간 판정.
        1순위: 앵커 직후의 첫 마커 (표 시작 라벨이면 표 자신의 마커가 바로 뒤따름).
        2순위: 앵커 직전 텍스트의 마지막 마커 (표 끝 소계행 앵커 케이스).
        마커 미발견 시 None(당기로 간주 — 연간 보고서 등 마커 없는 문서)."""
        fwd_mk = _forward_marker(content, entry_pos)
        if fwd_mk:
            return fwd_mk
        pre = content[max(0, entry_pos - 8000):entry_pos]
        period = None
        for line in _TAG_RE.sub("\n", pre).split("\n"):
            mk = _classify_marker(line.strip())
            if mk:
                period = mk
        return period

    def _scan_adjustment_table(content, entry_pos):
        """entry_pos(조정항목 표 시작 라벨) 이후의 상각비 행 합산.
        반환 (total, found_any). 전방 탐색 중 전기 마커를 만나면 중단
        (_collect_dep_rows 내 마커 상태 추적)."""
        fwd = content[max(0, entry_pos - 200):entry_pos + 30000]
        fwd_lines = [l.strip() for l in _TAG_RE.sub("\n", fwd).split("\n") if l.strip()]
        return _collect_dep_rows(fwd_lines)

    _UNIT_MULT = {"원": 1, "천원": 1_000, "백만원": 1_000_000, "억원": 100_000_000}
    _UNIT_RE = re.compile(r"단위[^)]*?(천원|백만원|억원|원)")

    def _detect_unit(content, entry_pos):
        """진입점 직전 텍스트에서 (단위: 원/천원/백만원/억원) 라벨 탐지. 없으면 None.
        (후방 표 케이스: 단위 라벨이 표 본문 앞에 있어 진입점과 멀 수 있음 → 5000자)"""
        pre_text = re.sub(r"<[^>]+>", " ", content[max(0, entry_pos - 5000):entry_pos])
        unit_matches = list(_UNIT_RE.finditer(pre_text))
        if unit_matches:
            return _UNIT_MULT[unit_matches[-1].group(1)]  # 가장 가까운 것
        return None

    def _detect_unit_entry(content, entry_pos):
        """진입점의 단위 판정. 표 시작 라벨 앵커(직후에 기간 마커가 오는 구조)는
        단위 라벨도 앵커 뒤(마커 옆 "(단위: …)")에 있으므로 전방 우선 탐색.
        그 외(표 끝 소계행 앵커 등)는 기존 후방 탐색."""
        if _forward_marker(content, entry_pos):
            fwd_text = re.sub(r"<[^>]+>", " ", content[entry_pos:entry_pos + 2500])
            m = _UNIT_RE.search(fwd_text)
            if m:
                return _UNIT_MULT[m.group(1)]
        return _detect_unit(content, entry_pos)

    def _to_won(total, unit_multiplier):
        """단위 적용. 라벨 미발견 시 값 크기로 추정하되, 상한 초과 시 폐기(None)."""
        guessed = unit_multiplier is None
        if guessed:
            if total >= 10**10:    # 100억 이상 → 원 단위
                unit_multiplier = 1
            elif total >= 10**7:   # 1천만 이상 → 천원 단위
                unit_multiplier = 1_000
            else:
                unit_multiplier = 1_000_000  # 백만원
        total_won = total * unit_multiplier
        # 단위 추정치 sanity guard: 매출/자산 대비 검증이 어려워 절대 상한으로 대체
        if guessed and total_won > HTML_DEP_ABS_CAP:
            print(f"    [경고] HTML 감가상각비 단위 추정값 {total_won:,}원이 상한(10조원) 초과 → 폐기")
            return None
        return total_won

    # ── 전략 2 (fallback): 자산별 변동표(roll-forward) 주석 파싱 ──
    # CF 조정 주석이 없는 분기보고서 대비. 유형/무형/사용권/투자부동산 각 자산군의
    # 변동표에서 당기 구간의 상각비 행을 추출해 합산.
    # 동일 자산군 표는 연결→별도 순으로 등장하므로 문서상 첫 번째로 값이 잡힌
    # 표(연결)를 채택하고 즉시 중단 → 연결+별도 이중합산 방지.
    # 각 튜플: (자산군 라벨, [표 제목 앵커들], [행 라벨 앵커들(표 내부 행, 후방 마커로 기간 판정)])
    RF_CLASSES = [
        ("유형자산", ["유형자산의 변동", "유형자산 변동내역"], []),
        ("무형자산", ["무형자산의 변동", "무형자산 변동내역",
                  "무형자산 및 영업권의 변동"], []),
        ("사용권자산", ["사용권자산의 변동", "사용권자산 변동내역"],
         ["리스사용권자산상각비", "사용권자산 감가상각비", "사용권자산감가상각비"]),
        ("투자부동산", ["투자부동산의 변동", "투자부동산 변동내역"], []),
    ]

    def _rf_detect_unit(content, entry_pos):
        """변동표의 단위 라벨 탐지: 표 제목 뒤에 (단위: …)가 오는 구조가 일반적이라
        전방 우선, 없으면 기존 후방 탐색."""
        fwd_text = _TAG_RE.sub(" ", content[entry_pos:entry_pos + 2500])
        m = _UNIT_RE.search(fwd_text)
        if m:
            return _UNIT_MULT[m.group(1)]
        return _detect_unit(content, entry_pos)

    def _rf_extract_row(content, entry_pos, backward_only=False):
        """변동표 앵커 이후에서 당기 구간의 상각비 행 금액(절대값, 표 단위) 추출.
        - 열 머리글 비교표(당분기|전분기): 행의 첫 숫자(당기 열)
        - 순차형 표(당분기 표→전분기 표): 숫자 연속열의 마지막(자산군별 열이 있으면 합계 열)
        기간 마커를 한 번도 못 본 표는 열 방향을 확정할 수 없어 보수적으로 포기(None).
        backward_only=True: 행 라벨 앵커(표 내부 행) — 소속 구간은 후방 마커로만 판정."""
        start_col_mode = False
        if backward_only:
            pre_lines = [l.strip() for l in
                         _TAG_RE.sub("\n", content[max(0, entry_pos - 4000):entry_pos]).split("\n")
                         if l.strip()]
            markers = [(i, _classify_marker(l)) for i, l in enumerate(pre_lines)]
            markers = [(i, mk) for i, mk in markers if mk]
            if not markers:
                return None
            if markers[-1][1] == "cur":
                pass  # 당기 구간의 행
            elif (markers[-1][1] == "prev" and len(markers) >= 2 and
                  markers[-2][1] == "cur" and markers[-1][0] - markers[-2][0] <= 2):
                start_col_mode = True  # 당기|전기 열 머리글 표의 행 → 첫 숫자가 당기
            else:
                return None  # 전기 표 구간의 행
        fwd = content[entry_pos:entry_pos + 15000]
        lines = [l.strip() for l in _TAG_RE.sub("\n", fwd).split("\n") if l.strip()]
        period = "cur" if backward_only else None
        col_mode = start_col_mode
        last_marker_i = None
        for i, line in enumerate(lines):
            marker = _classify_marker(line)
            if marker:
                if (marker == "prev" and period == "cur" and
                        last_marker_i is not None and i - last_marker_i <= 2):
                    col_mode = True  # 당기|전기 열 머리글
                elif marker == "prev":
                    if period == "cur":
                        break  # 당기 표 구간 종료 (행 미발견)
                    period = "prev"
                else:
                    period = "cur"
                    col_mode = False
                last_marker_i = i
                continue
            if period != "cur":
                continue  # 마커 없는 표는 열 방향 미상 → 수집 안 함
            ln = line.replace(" ", "")
            if ("상각비" in ln and "누계" not in ln and "대손" not in ln and
                    "손상" not in ln):
                nums = []
                for j in range(i + 1, min(i + 22, len(lines))):
                    cell = lines[j].strip()
                    num_m = re.match(r"^[(\s]*([\d,]+)[)\s]*$", cell)
                    if not num_m:
                        break
                    nums.append(int(num_m.group(1).replace(",", "")))
                if nums:
                    return nums[0] if col_mode else nums[-1]
        return None

    def _collect_rollforward(content):
        """자산군별 변동표에서 상각비를 추출해 합산 (원 단위). 유형자산 표를 못 찾으면
        파싱 실패로 보고 None (부분합 오채택 방지)."""
        class_vals = {}
        for cls_label, title_anchors, row_anchors in RF_CLASSES:
            found_val = None
            for anchor in title_anchors:
                for m in re.finditer(re.escape(anchor), content):
                    pos = m.start()
                    if _entry_period(content, pos) == "prev":
                        continue
                    raw = _rf_extract_row(content, pos)
                    if raw is not None and raw >= 0:
                        won = _to_won(raw, _rf_detect_unit(content, pos)) if raw else 0
                        if won is not None:
                            found_val = won
                            break
                if found_val is not None:
                    break
            if found_val is None:
                # 표 제목 앵커 실패 → 행 라벨 앵커 (리스 주석 내 사용권자산상각 행 등)
                for anchor in row_anchors:
                    for m in re.finditer(re.escape(anchor), content):
                        pos = m.start()
                        raw = _rf_extract_row(content, pos, backward_only=True)
                        if raw is not None and raw > 0:
                            won = _to_won(raw, _detect_unit(content, pos))
                            if won is not None:
                                found_val = won
                                break
                    if found_val is not None:
                        break
            if found_val is not None:
                class_vals[cls_label] = found_val
        if "유형자산" not in class_vals:
            return None
        total = sum(class_vals.values())
        return total if total > 0 else None

    best_total = None
    best_note_total = None  # _007XX 파일에서의 최대값
    best_fallback = None    # 키워드 진입점 실패 시 "조정" 근접 탐색 결과 (파일별 수집)
    best_rollfwd = None     # 자산별 변동표 fallback 결과

    names = zf.namelist()
    if not names:
        return None

    # 조정항목 표의 '시작 라벨'을 우선 앵커로 사용 (표 본문이 바로 뒤따름).
    # 구형 키워드("영업에서 창출된 현금" 등)는 표 끝 소계행일 수도 있어
    # _entry_period()로 뒤따르는 표의 기간(당기/전기)을 판정해 전기 표를 배제.
    # "영업활동현금흐름"은 DL이앤씨형 주석 표 제목이지만 재무제표 본문/요약재무정보에도
    # 흔한 라벨이라, 직후에 당기 마커가 오는(주석 표 시그니처) 진입점만 허용.
    cf_keywords = ["조정을 위한 가감", "순이익에 대한 조정", "비현금항목의 조정",
                   "현금흐름에 대한 조정",
                   "영업으로부터 창출된 현금", "영업에서 창출된 현금",
                   "영업활동 현금흐름 중 조정", "현금흐름표에 대한 정보",
                   "현금흐름표에 관한 정보",
                   "현금흐름표 관련", "조정항목 내역", "조정의 내역"]
    GATED_CF_KEYWORDS = ["영업활동현금흐름"]

    for fname in names:
        try:
            with zf.open(fname) as f:
                content = f.read().decode("utf-8", errors="replace")
        except Exception:
            continue

        # CF 주석 진입점 찾기: 키워드 방식
        cf_entry_points = []
        for kw in cf_keywords:
            for m in re.finditer(re.escape(kw), content):
                cf_entry_points.append((m.start(), False))
        for kw in GATED_CF_KEYWORDS:
            for m in re.finditer(re.escape(kw), content):
                cf_entry_points.append((m.start(), True))

        file_found = False
        for entry_pos, gated in cf_entry_points:
            if gated and _forward_marker(content, entry_pos) != "cur":
                continue  # 주석 표 시그니처(직후 당기 마커) 없는 진입점 배제
            if _entry_period(content, entry_pos) == "prev":
                continue  # 전기(전분기) 표 → 수집 금지
            total, found_any = _scan_adjustment_table(content, entry_pos)
            if found_any and total > 0:
                total_won = _to_won(total, _detect_unit_entry(content, entry_pos))
                if total_won is None:
                    continue
                file_found = True
                if "_007" in fname:
                    if best_note_total is None or total_won > best_note_total:
                        best_note_total = total_won
                else:
                    if best_total is None or total_won > best_total:
                        best_total = total_won

        # 키워드 진입점이 이 파일에서 성과가 없으면 "조정" 근접 탐색 fallback을
        # 파일별로 즉시 수행 (과거: 루프 종료 후 마지막 파일 변수 재사용 버그 → 수정)
        if not file_found:
            for m in re.finditer("조정", content):
                snippet = content[m.start():m.start() + 3000]
                if "감가상각비" in snippet and "대손상각비" not in snippet[:300]:
                    total, found_any = _scan_adjustment_table(content, m.start())
                    if found_any and total > 0:
                        total_won = _to_won(total, _detect_unit(content, m.start()))
                        if total_won is not None and (best_fallback is None or total_won > best_fallback):
                            best_fallback = total_won
                    break

        # 전략 2: 자산별 변동표 합산 (CF 주석 실패 시 채택, 성공 시 교차검증용)
        rf_total = _collect_rollforward(content)
        if rf_total and (best_rollfwd is None or rf_total > best_rollfwd):
            best_rollfwd = rf_total

    # 키워드 기반 결과 우선, 없으면 "조정" 근접 탐색, 최후에 자산별 변동표 합산
    result_val = best_note_total or best_total or best_fallback
    if result_val and best_rollfwd and best_rollfwd > result_val * 1.3:
        # 교차검증: 변동표 합산이 CF 주석 결과보다 유의하게 크면 과소집계 가능성 안내
        # (변동표는 사용권자산 등 일부 자산군 누락으로 과소집계되기 쉬워 채택은 CF 우선)
        print(f"    [주의] HTML 감가상각비 교차검증 차이: CF주석 {result_val:,}원 "
              f"vs 자산별 변동표 {best_rollfwd:,}원 → CF주석 채택")
    if not result_val:
        result_val = best_rollfwd
    if result_val and result_val > 0:
        return {"total": result_val}
    return None


def fetch_dart_financial(corp_code, year, quarter, fs_div="CFS"):
    """DART 재무제표 조회. 반환: (items 리스트 또는 None, 사용된 fs_div 또는 None)."""
    reprt_code = REPRT_CODES[quarter]
    try:
        data = dart_api_call("fnlttSinglAcntAll",
                             corp_code=corp_code,
                             bsns_year=str(year),
                             reprt_code=reprt_code,
                             fs_div=fs_div)
    except Exception as e:
        print(f"    API 오류 ({year} {quarter}): {e}")
        return None, None

    status = data.get("status")
    if status != "000":
        msg = data.get("message", "")
        # 사용한도/인증/시스템 오류 → 분기 누락으로 조용히 넘기지 않고 빌드 중단
        if status in ("010", "011", "012", "020", "021", "800"):
            raise RuntimeError(f"DART API 오류 status={status} ({msg}) — 빌드를 중단합니다.")
        # 013/014: 조회 데이터 없음 → 연결(CFS) 실패 시 별도(OFS) 대체 조회 (명시적 경고)
        if status in ("013", "014"):
            if fs_div == "CFS":
                print(f"\n    [경고] {year} {quarter}: 연결(CFS) 데이터 없음(status={status}) → 별도(OFS) 대체 조회")
                return fetch_dart_financial(corp_code, year, quarter, "OFS")
            return None, None
        print(f"\n    [경고] {year} {quarter}: DART 응답 오류 status={status} ({msg})")
        return None, None

    return data.get("list", []), fs_div


def _ord_int(item):
    """item['ord'] 안전 변환 (빈 문자열/누락/비숫자 → 0)."""
    try:
        return int(item.get("ord") or 0)
    except (ValueError, TypeError):
        return 0


def build_dart_data(corp_code, years):
    """
    DART API로 4개년 x 4분기 데이터 구축.
    반환: {
        'BS': OrderedDict { display_name: { (year,q): 금액 } },
        'IS': OrderedDict { ... },
        'CIS': OrderedDict { ... },
        'by_id': { account_id: { (year,q): 금액 } }   ← account_id 기반 조회용
    }
    """
    SJ_MAP = {
        "재무상태표": "BS",
        "손익계산서": "IS",
        "포괄손익계산서": "CIS",
        "현금흐름표": "CF",
    }

    merged = {"BS": {}, "IS": {}, "CIS": {}, "CF": {}}
    display_names = {"BS": {}, "IS": {}, "CIS": {}, "CF": {}}
    orders = {"BS": {}, "IS": {}, "CIS": {}, "CF": {}}
    name_to_aid = {"BS": {}, "IS": {}, "CIS": {}, "CF": {}}   # account_nm → canonical account_id
    name_priority = {"BS": {}, "IS": {}, "CIS": {}, "CF": {}}  # canonical_aid → period_rank (최신 우선)
    by_id = {}  # account_id -> { (year,q): 금액 }
    cf_aids = set()      # 현금흐름표(CF)에 등장한 원본 account_id (감가상각비 스캔 제한용)
    fs_div_used = {}     # (year,q) → "CFS"/"OFS" (연결/별도 어느 재무제표를 썼는지)
    bs_classification = {}  # canonical_aid → 대분류 (유동자산/비유동자산/유동부채/비유동부채/자본)
    bs_orig_aids = {}  # canonical_aid → {원본 aid들} (이름병합 역추적용)

    # 조회 대상 분기 결정 (미래 분기 스킵)
    from datetime import date
    _today = date.today()
    _q_start = {"1Q": 1, "2Q": 4, "3Q": 7, "4Q": 10}
    query_periods = []
    for year in years:
        for q in ["1Q", "2Q", "3Q", "4Q"]:
            yr_int = int(year)
            if yr_int > _today.year or (yr_int == _today.year and _q_start[q] > _today.month):
                continue  # 아직 시작되지 않은 분기 스킵
            query_periods.append((year, q))

    total = len(query_periods)
    count = 0

    for year, q in query_periods:
        count += 1
        sys.stdout.write(f"\r  DART API 조회 중... ({count}/{total}) {year} {q}  ")
        sys.stdout.flush()

        items, used_fs_div = fetch_dart_financial(corp_code, year, q)
        if not items:
            time.sleep(0.3)
            continue
        fs_div_used[(year, q)] = used_fs_div

        # BS 항목 섹션 사전 분류 (유동/비유동 동명 계정 구분용)
        bs_section_this_period = {}
        cur_bs = None
        for bsi in sorted(
            [i for i in items if i["sj_nm"] == "재무상태표"],
            key=_ord_int
        ):
            baid = bsi["account_id"]
            bname = bsi["account_nm"]
            if baid in BS_SECTION_MARKERS:
                cur_bs = BS_SECTION_MARKERS[baid]
            # 합계행 → 섹션 전환
            if baid == "ifrs-full_Assets":
                cur_bs = None
            elif baid == "ifrs-full_Liabilities":
                cur_bs = "자본"
            elif baid == "ifrs-full_EquityAndLiabilities":
                cur_bs = None
            bsi_ord = _ord_int(bsi)
            # 매각예정 자산 → 유동자산, 매각예정 부채 → 유동부채
            if baid in BS_HFS_ASSET_IDS or bname in BS_HFS_ASSET_NAMES:
                bs_section_this_period[bsi_ord] = "유동자산"
            elif baid in BS_HFS_LIAB_IDS or bname in BS_HFS_LIAB_NAMES:
                bs_section_this_period[bsi_ord] = "유동부채"
            # 자본 항목 강제 분류 (어떤 섹션에 있든 자본으로)
            elif baid in BS_EQUITY_FORCE_AIDS or bname in BS_EQUITY_FORCE_NAMES:
                bs_section_this_period[bsi_ord] = "자본"
            elif cur_bs:
                bs_section_this_period[bsi_ord] = cur_bs

        for sj_name, key in SJ_MAP.items():
            for item in [i for i in items if i["sj_nm"] == sj_name]:
                aid = item["account_id"]
                name = item["account_nm"]
                ord_val = _ord_int(item)
                raw = item.get("thstrm_amount", "")

                # 비표준 account_id는 이름 기반으로 개별 처리
                is_nonstandard = "미사용" in aid or aid.startswith("-")

                # BS account_id 별칭 적용 (기간별 ID 변경 대응)
                if key == "BS" and aid in BS_AID_ALIASES:
                    aid = BS_AID_ALIASES[aid]

                # BS 항목은 섹션:이름으로 병합 (유동/비유동 동명 계정 분리)
                # 공백 제거하여 "기타유동부채" == "기타 유동부채" 동일 키 처리
                if key == "BS":
                    section = bs_section_this_period.get(ord_val, "")
                    name_key = f"{section}:{name.replace(' ', '')}"
                    # BS 이름 별칭 적용 (같은 개념의 항목명 변경 대응)
                    if name_key in BS_NAME_ALIASES:
                        name_key = BS_NAME_ALIASES[name_key]
                else:
                    name_key = name

                # 1) 이름(섹션 포함)이 같은 항목이 존재 → 기존 항목에 병합
                # 2) account_id로 이미 존재 (표준 ID만) → 그대로 사용 + name_key 등록
                # 3) 둘 다 새로움 → 신규 등록
                if name_key in name_to_aid[key]:
                    canonical_aid = name_to_aid[key][name_key]
                elif not is_nonstandard and aid in merged[key]:
                    canonical_aid = aid
                    name_to_aid[key].setdefault(name_key, canonical_aid)
                else:
                    canonical_aid = f"{aid}__{name_key}" if is_nonstandard else aid
                    name_to_aid[key][name_key] = canonical_aid

                if canonical_aid not in merged[key]:
                    merged[key][canonical_aid] = {}
                merged[key][canonical_aid][(year, q)] = raw

                # 표시명/정렬순서는 가장 최근 기간 기준으로 유지
                period_rank = int(year) * 10 + int(q[0])
                if period_rank >= name_priority[key].get(canonical_aid, 0):
                    display_names[key][canonical_aid] = name
                    orders[key][canonical_aid] = ord_val
                    name_priority[key][canonical_aid] = period_rank

                # by_id: 원본 account_id 유지 (손익계산서 템플릿 매칭용)
                if aid not in by_id:
                    by_id[aid] = {}
                by_id[aid][(year, q)] = raw

                # 현금흐름표 계정 추적 (감가상각비 substring 스캔을 CF 항목으로 제한)
                if key == "CF":
                    cf_aids.add(aid)

                # 비표준 ID → 표준 ID 역매핑 (항목명 기반)
                # "-표준계정코드 미사용-" 회사에서도 IS 템플릿/재무비율 매칭 가능하도록
                if is_nonstandard and key in ("IS", "CIS"):
                    std_aid = _NONSTANDARD_NAME_TO_AID.get(name.replace(" ", ""))
                    if std_aid:
                        if std_aid not in by_id:
                            by_id[std_aid] = {}
                        by_id[std_aid].setdefault((year, q), raw)

                # BS 원본 aid 역추적
                if key == "BS":
                    bs_orig_aids.setdefault(canonical_aid, set()).add(aid)

        # 재무상태표 항목 대분류 (ord 순서 기반)
        bs_ordered = sorted(
            [i for i in items if i["sj_nm"] == "재무상태표"],
            key=_ord_int
        )
        cur_section = None
        for bsi in bs_ordered:
            bsi_aid = bsi["account_id"]
            bsi_name = bsi["account_nm"]
            if bsi_aid in BS_SECTION_MARKERS:
                cur_section = BS_SECTION_MARKERS[bsi_aid]
            # 합계행 → 섹션 전환 (자산총계 후 리셋, 부채총계 후 자본)
            if bsi_aid == "ifrs-full_Assets":
                cur_section = None
            elif bsi_aid == "ifrs-full_Liabilities":
                cur_section = "자본"
            elif bsi_aid == "ifrs-full_EquityAndLiabilities":
                cur_section = None
            # 섹션 헤더/합계는 분류하지 않음 (별도 표시)
            if bsi_aid in BS_SECTION_HEADER_IDS or bsi_aid in BS_TOTAL_IDS:
                continue
            # 매각예정/자본 항목 강제 분류
            effective_section = cur_section
            if bsi_aid in BS_HFS_ASSET_IDS or bsi_name in BS_HFS_ASSET_NAMES:
                effective_section = "유동자산"
            elif bsi_aid in BS_HFS_LIAB_IDS or bsi_name in BS_HFS_LIAB_NAMES:
                effective_section = "유동부채"
            elif bsi_aid in BS_EQUITY_FORCE_AIDS or bsi_name in BS_EQUITY_FORCE_NAMES:
                effective_section = "자본"
            if effective_section:
                # section-qualified name으로 조회 (병합 키와 동일)
                # 별칭 적용: account_id + name 모두
                resolved_aid = BS_AID_ALIASES.get(bsi_aid, bsi_aid)
                bs_name_key = f"{effective_section}:{bsi_name.replace(' ', '')}"
                bs_name_key = BS_NAME_ALIASES.get(bs_name_key, bs_name_key)
                if resolved_aid in merged["BS"]:
                    c_aid = resolved_aid
                elif bs_name_key in name_to_aid["BS"]:
                    c_aid = name_to_aid["BS"][bs_name_key]
                else:
                    c_aid = resolved_aid
                bs_classification[c_aid] = effective_section

        time.sleep(0.3)

    print()

    # 별도 기준 회사: IS가 비어있고 CIS에 매출/영업이익이 있으면 CIS → IS로 복사
    if not merged["IS"] and merged["CIS"]:
        print("  [별도 기준] 손익계산서 없음 → 포괄손익계산서에서 IS 항목 보완")
        for caid, values in merged["CIS"].items():
            merged["IS"][caid] = values
            display_names["IS"][caid] = display_names["CIS"].get(caid, caid)
            orders["IS"][caid] = orders["CIS"].get(caid, 999)
            if caid not in by_id:
                by_id[caid] = {}
            for k, v in values.items():
                by_id[caid][k] = v

    result = {"by_id": by_id}
    for key in ["BS", "IS", "CIS", "CF"]:
        sorted_aids = sorted(merged[key].keys(), key=lambda a: orders[key].get(a, 999))
        od = OrderedDict()
        for aid in sorted_aids:
            dn = display_names[key][aid]
            if dn in od:
                # 표시명 충돌 시 덮어쓰기 방지 — 접미사로 구분
                n = 2
                while f"{dn}({n})" in od:
                    n += 1
                dn = f"{dn}({n})"
            od[dn] = merged[key][aid]
        result[key] = od

    # 금융업 감지: 유동/비유동 분류가 하나도 없으면 금융업
    normal_sections = {"유동자산", "비유동자산", "유동부채", "비유동부채"}
    is_financial = not bool(normal_sections & set(bs_classification.values()))

    if is_financial and merged["BS"]:
        # 금융업: total ord 기반 자산/부채/자본 분류
        total_ords = {}
        for caid in merged["BS"]:
            orig = bs_orig_aids.get(caid, {caid}) | {caid}
            for oid in orig:
                if oid in BS_TOTAL_IDS:
                    total_ords[oid] = orders["BS"].get(caid, 999)

        equity_ord = total_ords.get("ifrs-full_Equity", 999)
        eql_ord = total_ords.get("ifrs-full_EquityAndLiabilities", 999)

        for caid in merged["BS"]:
            orig = bs_orig_aids.get(caid, {caid}) | {caid}
            if orig & BS_TOTAL_IDS or orig & BS_SECTION_HEADER_IDS:
                continue
            item_ord = orders["BS"].get(caid, 999)
            if item_ord < equity_ord:
                bs_classification[caid] = "자산"
            elif item_ord < eql_ord:
                bs_classification[caid] = "자본"
            else:
                bs_classification[caid] = "부채"
        print(f"  [금융업 감지] 자산/부채/자본 분류 적용")

    # 재무상태표 상세 정보
    result["bs_merged"] = merged["BS"]
    result["bs_names"] = display_names["BS"]
    result["bs_orders"] = orders["BS"]
    result["bs_classification"] = bs_classification
    result["bs_orig_aids"] = bs_orig_aids
    result["bs_is_financial"] = is_financial

    # XBRL fallback: CF에서 감가상각비를 못 잡은 기간에 대해 XBRL에서 추출
    xbrl_dep = {}
    dep_breakdown = {}  # col_key → {adopted, source, xbrl_total, html_total, components} (EBITDA 근거용)
    missing_periods = []
    for year in years:
        for q in ["1Q", "2Q", "3Q", "4Q"]:
            col_key = (year, q)
            # 해당 기간에 데이터가 있는지 확인 (매출액 등)
            has_data = any(col_key in vals for vals in merged["IS"].values()) or \
                       any(col_key in vals for vals in merged["CIS"].values())
            if not has_data:
                continue
            dep_val = _calc_depreciation(by_id, col_key, cf_aids)
            if dep_val is None:
                missing_periods.append(col_key)

    if missing_periods:
        # 2차: XBRL 우선 채택. HTML(본문 파싱)은 XBRL 미확보/0일 때만 사용
        # (기존 max() 채택은 과대집계된 HTML 값을 체계적으로 선택하는 문제 → 수정)
        print(f"  감가상각비 미확인 {len(missing_periods)}개 기간 → XBRL(우선)+HTML(보조) 조회...")
        xbrl_dep_aid = "xbrl_depreciation_total"
        if xbrl_dep_aid not in by_id:
            by_id[xbrl_dep_aid] = {}
        cf_aids.add(xbrl_dep_aid)

        for col_key in missing_periods:
            year, q = col_key
            # HTML(CF 조정항목 주석) 우선: 유형+무형+사용권 상각이 항목별로 명세된
            # 원문 표라서 구성 완결성이 높음. XBRL은 보고서별 태그 편차로
            # 일부 구성요소 누락/컨텍스트 오인 사례 존재 (예: 유형 감가상각만 태깅).
            html_val = 0
            html_result = fetch_html_depreciation(corp_code, year, q)
            if html_result:
                html_val = html_result.get("total", 0)
            xbrl_val = 0
            xbrl_comps = []
            xbrl_result = fetch_xbrl_depreciation(corp_code, year, q)
            if xbrl_result:
                xbrl_val = xbrl_result.get("total", 0)
                xbrl_comps = xbrl_result.get("components", []) or []

            if html_val:
                best, source = html_val, "HTML"
                if xbrl_val and abs(html_val - xbrl_val) > max(html_val, xbrl_val) * 0.10:
                    print(f"    [주의] {year} {q} 감가상각비 출처 간 10% 초과 차이: "
                          f"HTML {html_val:,} vs XBRL {xbrl_val:,} → HTML(주석 명세) 채택")
            elif xbrl_val:
                best, source = xbrl_val, "XBRL"
            else:
                best, source = 0, None
            if best:
                xbrl_dep[col_key] = best
                by_id[xbrl_dep_aid][col_key] = str(best)
                print(f"    {year} {q}: {best:,}원 (출처: {source})")
            # EBITDA 근거: 구성요소/총계 출처를 col_key별로 보존
            dep_breakdown[col_key] = {
                "adopted": best,
                "source": ("XBRL(합산태그)" if source == "XBRL"
                           else "HTML(CF주석 본문)" if source == "HTML" else None),
                "xbrl_total": xbrl_val,
                "html_total": html_val,
                "components": xbrl_comps,
            }
            time.sleep(0.3)

        # 3차: 연도 내 정합성 검사 — 연간(4Q) 누적은 3Q 누적 이상이어야 함.
        # 연간 XBRL이 3Q 누적보다 작으면 잘못된 컨텍스트(반기 등)를 잡은 것 →
        # HTML 값으로 폴백, HTML도 3Q 누적 미만이면 폐기(공란).
        for _year in years:
            _k3, _k4 = (_year, "3Q"), (_year, "4Q")
            _v3, _v4 = xbrl_dep.get(_k3), xbrl_dep.get(_k4)
            if _v3 and _v4 and _v4 < _v3:
                _bd = dep_breakdown.setdefault(_k4, {})
                # 채택되지 않은 반대 출처를 대체 후보로 시도
                _alts = [("HTML(CF주석 본문, 연간값 정합성 실패로 대체)", _bd.get("html_total") or 0),
                         ("XBRL(합산태그, 연간값 정합성 실패로 대체)", _bd.get("xbrl_total") or 0)]
                _fixed = False
                for _src, _alt in _alts:
                    if _alt and _alt != _v4 and _alt >= _v3:
                        print(f"    [정합성] {_year} 4Q(연간) 채택값 {_v4:,}원 < 3Q 누적 {_v3:,}원 "
                              f"→ 대체 출처 {_alt:,}원 채택")
                        xbrl_dep[_k4] = _alt
                        by_id[xbrl_dep_aid][_k4] = str(_alt)
                        _bd["adopted"] = _alt
                        _bd["source"] = _src
                        _fixed = True
                        break
                if not _fixed:
                    print(f"    [정합성 경고] {_year} 4Q(연간) 감가상각비 {_v4:,}원이 "
                          f"3Q 누적 {_v3:,}원보다 작음 → 신뢰 불가, 공란 처리")
                    xbrl_dep.pop(_k4, None)
                    by_id[xbrl_dep_aid].pop(_k4, None)
                    _bd["adopted"] = 0
                    _bd["source"] = None

        # 4차: 연간-분기 구성 정합성 검사 — 4Q 암묵 차분(연간-3Q누적 등)이
        # 분기 차분 최대치의 1.8배를 크게 초과하면, 그 해 분기 누적 시리즈가
        # 연간과 다른 구성(구성요소 누락 파싱)일 가능성 → 분기 값 공란 처리.
        for _year in years:
            _cums = [(q, xbrl_dep.get((_year, q))) for q in ("1Q", "2Q", "3Q")]
            _have = [(q, v) for q, v in _cums if v]
            _annual = xbrl_dep.get((_year, "4Q"))
            if not _annual or len(_have) < 2:
                continue
            _diffs = []
            _prev = 0
            for q, v in _have:
                _diffs.append(v - _prev)
                _prev = v
            _q4diff = _annual - _prev  # 연간 - 마지막 확보 누적
            _maxd = max(_diffs)
            if _maxd > 0 and _q4diff > 1.8 * _maxd and (_q4diff - _maxd) > 2_000_000_000:
                print(f"    [정합성 경고] {_year}년 분기 감가상각비 시리즈가 연간과 불일치 "
                      f"(4Q 암묵 차분 {_q4diff:,}원 ≫ 분기 최대 {_maxd:,}원) → "
                      f"해당 연도 1~3Q 감가상각비/EBITDA 공란 처리 (연간값은 유지)")
                for q, v in _have:
                    xbrl_dep.pop((_year, q), None)
                    by_id[xbrl_dep_aid].pop((_year, q), None)
                    _bdq = dep_breakdown.get((_year, q))
                    if _bdq:
                        _bdq["adopted"] = 0
                        _bdq["source"] = None

        found = len(xbrl_dep)
        print(f"  감가상각비: {found}/{len(missing_periods)}개 기간 확보")

    result["xbrl_depreciation"] = xbrl_dep
    result["depreciation_breakdown"] = dep_breakdown
    result["cf_aids"] = cf_aids
    result["fs_div_used"] = fs_div_used

    return result


# ──────────────────────────────────────────────
# 엑셀 생성
# ──────────────────────────────────────────────
def parse_amount(val):
    """금액 문자열 → 숫자. 실패 시 None (원본 문자열 반환 금지).
    괄호 음수 "(1,234)" → -1234, "-" 단독 → None, 콤마/공백 제거."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return val
    s = str(val).replace(",", "").replace(" ", "").strip()
    if not s or s == "-":
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
        if not s or s == "-":
            return None
    try:
        num = int(s)
    except ValueError:
        try:
            num = float(s)
        except ValueError:
            return None
    return -num if neg else num


# 기본 시트용 스타일
TITLE_FONT = Font(bold=True, size=14)
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, size=11, color="FFFFFF")
YEAR_FILL = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
YEAR_FONT = Font(bold=True, size=11)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
Q4_BORDER = Border(
    left=Side(style="thin"), right=Side(style="medium"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)


def write_financial_sheet(ws, title, all_items, years):
    """기본 시트 작성 (재무상태표, 포괄손익계산서용)"""
    columns = [(y, q) for y in years for q in ["1Q", "2Q", "3Q", "4Q"]]

    if not all_items:
        ws.cell(row=1, column=1, value=f"{title} - 데이터 없음")
        return 0

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=1 + len(columns))
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.cell(row=2, column=1 + len(columns), value="(단위: 원)").font = Font(size=9, italic=True)
    ws.cell(row=2, column=1 + len(columns)).alignment = Alignment(horizontal="right")

    row = 3
    cell = ws.cell(row=row, column=1, value="")
    cell.fill = YEAR_FILL
    cell.border = THIN_BORDER
    for i, year in enumerate(years):
        start_col = 2 + i * 4
        ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=start_col + 3)
        cell = ws.cell(row=row, column=start_col, value=f"{year}년")
        cell.font = YEAR_FONT
        cell.fill = YEAR_FILL
        cell.alignment = Alignment(horizontal="center")
        for c in range(start_col, start_col + 4):
            ws.cell(row=row, column=c).border = THIN_BORDER
            ws.cell(row=row, column=c).fill = YEAR_FILL

    row = 4
    cell = ws.cell(row=row, column=1, value="항목")
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.border = THIN_BORDER
    cell.alignment = Alignment(horizontal="center")

    for j, (year, q) in enumerate(columns, 2):
        label = q if q != "4Q" else "연간"
        cell = ws.cell(row=row, column=j, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        cell.border = Q4_BORDER if q == "4Q" else THIN_BORDER

    row = 5
    for item_name, col_vals in all_items.items():
        cell = ws.cell(row=row, column=1, value=item_name)
        cell.border = THIN_BORDER
        cell.font = Font(size=11)

        for j, col_key in enumerate(columns, 2):
            val = parse_amount(col_vals.get(col_key))
            cell = ws.cell(row=row, column=j, value=val)
            cell.alignment = Alignment(horizontal="right")
            cell.border = Q4_BORDER if col_key[1] == "4Q" else THIN_BORDER
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0"
        row += 1

    ws.column_dimensions["A"].width = 40
    for j in range(2, 2 + len(columns)):
        ws.column_dimensions[get_column_letter(j)].width = 20
    ws.freeze_panes = "B5"

    return len(all_items)


def get_val_by_ids(by_id, ids, col_key):
    """account_id 리스트에서 첫 번째 매칭되는 값 반환"""
    for aid in ids:
        # 정확한 매칭
        if aid in by_id and col_key in by_id[aid]:
            v = parse_amount(by_id[aid][col_key])
            if v is not None:
                return v
        # 접두사 매칭 (회사별 커스텀 account_id 대응)
        # 단, 다음 문자가 영숫자면 다른 계정 (예: Equity ↛ EquityAndLiabilities)
        for full_aid in by_id:
            if (full_aid.startswith(aid)
                    and (len(full_aid) == len(aid) or not full_aid[len(aid)].isalnum())
                    and col_key in by_id[full_aid]):
                v = parse_amount(by_id[full_aid][col_key])
                if v is not None:
                    return v
    return None


# 현금흐름표에서 감가상각비 관련 account_id 목록
# 1순위: 유형+무형 합산 항목
DEPRECIATION_IDS_COMBINED = [
    "ifrs-full_AdjustmentsForDepreciationAndAmortisationExpense",
    "ifrs-full_DepreciationAndAmortisationExpense",
    "xbrl_depreciation_total",  # XBRL fallback 가상 항목
]
# 2순위: 유형자산 감가상각비 (개별)
DEPRECIATION_IDS_TANGIBLE = [
    "ifrs-full_AdjustmentsForDepreciationExpense",
    "ifrs-full_DepreciationExpense",
    "dart_DepreciationExpenseOfPropertyPlantAndEquipment",
]
# 2순위: 무형자산 상각비 (개별)
DEPRECIATION_IDS_INTANGIBLE = [
    "ifrs-full_AdjustmentsForAmortisationExpense",
    "ifrs-full_AmortisationExpense",
    "dart_AmortisationExpenseOfIntangibleAssets",
]


def _calc_depreciation(by_id, col_key, cf_aids=None):
    """현금흐름표에서 감가상각비 계산 (유형+무형 합산).
    주의: 분기보고서의 CF/XBRL/HTML 감가상각비는 누적값(1Q=3M, 2Q=6M, 3Q=9M, 4Q=연간)."""
    # 1순위: 합산 항목이 있으면 그대로 사용
    combined = get_val_by_ids(by_id, DEPRECIATION_IDS_COMBINED, col_key)
    if combined is not None:
        return combined

    # 2순위: 유형 + 무형 개별 합산
    tangible = get_val_by_ids(by_id, DEPRECIATION_IDS_TANGIBLE, col_key)
    intangible = get_val_by_ids(by_id, DEPRECIATION_IDS_INTANGIBLE, col_key)

    if tangible is not None or intangible is not None:
        return (tangible or 0) + (intangible or 0)

    # 3순위: account_id에 depreci/amortis가 포함된 항목 검색
    # cf_aids가 주어지면 현금흐름표(CF) 계정만 후보로 제한.
    # Accumulated(감가상각누계액)·음수 값 제외. 후보 4개 이상이면 모호 → 합산 생략.
    candidates = []
    for aid, vals in by_id.items():
        if col_key not in vals:
            continue
        if cf_aids is not None and aid not in cf_aids:
            continue
        aid_lower = aid.lower()
        if "accumulated" in aid_lower:
            continue
        if ("depreci" in aid_lower or "amortis" in aid_lower) and "adjustment" not in aid_lower:
            # 재무상태표의 상각후원가 항목 제외
            if "atamortisedcost" in aid_lower or "financialasset" in aid_lower:
                continue
            v = parse_amount(vals[col_key])
            if v is not None and v > 0:
                candidates.append(v)
    if not candidates:
        return None
    if len(candidates) > 3:
        print(f"    [경고] {col_key[0]} {col_key[1]} 감가상각비 후보 계정 {len(candidates)}개 — "
              f"모호하여 substring 합산 생략")
        return None
    return sum(candidates)


# ── 분기 컬럼 의미 ──
# 손익 항목(thstrm_amount): 1Q/2Q/3Q 컬럼 = 해당 분기 3개월 값, 4Q 컬럼 = 연간 값.
# 반면 감가상각비(CF/XBRL/HTML)는 보고서 누적값이므로 2Q/3Q 컬럼은
# 직전 분기 누적을 차감해 3개월 값으로 변환해야 영업이익(3개월)과 정합.
_QDEP_WARNED = set()


def get_quarter_depreciation(by_id, col_key, cf_aids=None):
    """컬럼 의미에 맞춘 감가상각비.
    1Q(누적=3개월)/4Q(연간)는 누적값 그대로, 2Q/3Q는 cum(당분기)-cum(직전분기).
    직전 분기 누적이 없으면 None + 경고 (3개월 영업이익과 누적 감가상각비 혼합 금지)."""
    year, q = col_key
    cum = _calc_depreciation(by_id, col_key, cf_aids)
    if cum is None:
        return None
    if q in ("1Q", "4Q"):
        return cum
    prev_q = "1Q" if q == "2Q" else "2Q"
    prev_cum = _calc_depreciation(by_id, (year, prev_q), cf_aids)
    if prev_cum is None:
        if col_key not in _QDEP_WARNED:
            _QDEP_WARNED.add(col_key)
            print(f"    [경고] {year} {q} 감가상각비: 직전 분기({prev_q}) 누적값 없음 → "
                  f"3개월 값 산출 불가, 해당 분기 감가상각비/EBITDA 공란 처리")
        return None
    if cum < prev_cum:
        # 누적값은 단조 증가해야 함 — 감소하면 둘 중 하나가 잘못된 컨텍스트(반기 등)
        if col_key not in _QDEP_WARNED:
            _QDEP_WARNED.add(col_key)
            print(f"    [정합성 경고] {year} {q} 누적 감가상각비({cum:,})가 직전 분기"
                  f"({prev_cum:,})보다 작음 → 신뢰 불가, 해당 분기 감가상각비/EBITDA 공란 처리")
        return None
    return cum - prev_cum


def write_is_template_sheet(wb, dart_data, company_name):
    """표준양식 템플릿에 맞춰 손익계산서 시트 작성"""
    if not os.path.exists(IS_TEMPLATE_PATH):
        print("  [경고] 표준양식 파일 없음, 기본 형식 사용")
        return None

    # 템플릿 로드
    tmpl_wb = load_workbook(IS_TEMPLATE_PATH)
    tmpl_ws = tmpl_wb["일반회사_손익계산서"]

    # 템플릿의 모든 셀을 새 시트에 복사
    ws = wb.create_sheet("손익계산서", 0)

    # 열 너비 복사
    for col_letter in [get_column_letter(i) for i in range(1, tmpl_ws.max_column + 1)]:
        if tmpl_ws.column_dimensions[col_letter].width:
            ws.column_dimensions[col_letter].width = tmpl_ws.column_dimensions[col_letter].width

    # 행 높이 복사
    for r in range(1, tmpl_ws.max_row + 1):
        if tmpl_ws.row_dimensions[r].height:
            ws.row_dimensions[r].height = tmpl_ws.row_dimensions[r].height

    # 셀 복사 (스타일 + 값)
    for row in tmpl_ws.iter_rows(min_row=1, max_row=tmpl_ws.max_row, max_col=tmpl_ws.max_column):
        for src_cell in row:
            dst_cell = ws.cell(row=src_cell.row, column=src_cell.column, value=src_cell.value)
            dst_cell.font = copy.copy(src_cell.font)
            dst_cell.fill = copy.copy(src_cell.fill)
            dst_cell.border = copy.copy(src_cell.border)
            dst_cell.alignment = copy.copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format

    by_id = dart_data["by_id"]

    # 헤더 동적 갱신 (정적 템플릿 헤더 → TEMPLATE_COLUMNS 시점)
    _write_dynamic_header(ws)

    # 데이터 채우기 (C2~R16, col 3~18)
    for row_num, mapping in TEMPLATE_ROWS.items():
        for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
            cell = ws.cell(row=row_num, column=col_idx + 3)  # C열부터 시작

            if mapping["type"] == "account":
                val = get_val_by_ids(by_id, mapping["ids"], col_key)
                if val is not None:
                    cell.value = val

            elif mapping["type"] == "calc":
                formula = mapping["formula"]

                if formula == "cost_ratio":
                    revenue = get_val_by_ids(by_id, ["ifrs-full_Revenue"], col_key)
                    cogs = get_val_by_ids(by_id, ["ifrs-full_CostOfSales"], col_key)
                    if revenue and cogs and revenue != 0:
                        cell.value = round(cogs / revenue * 100, 1)
                        cell.number_format = '0.0"%"'

                elif formula == "sga_ratio":
                    revenue = get_val_by_ids(by_id, ["ifrs-full_Revenue"], col_key)
                    sga = get_val_by_ids(by_id, ["dart_TotalSellingGeneralAdministrativeExpenses",
                                                        "ifrs-full_SellingGeneralAndAdministrativeExpense"], col_key)
                    if revenue and sga and revenue != 0:
                        cell.value = round(sga / revenue * 100, 1)
                        cell.number_format = '0.0"%"'

                elif formula == "non_op_income":
                    # 영업외수익 = 기타수익 + 금융수익
                    other_gain = get_val_by_ids(by_id, ["dart_OtherGains"], col_key) or 0
                    fin_income = get_val_by_ids(by_id, ["ifrs-full_FinanceIncome"], col_key) or 0
                    val = other_gain + fin_income
                    if val:
                        cell.value = val

                elif formula == "non_op_expense":
                    # 영업외비용 = 기타비용 + 금융비용 (금융비용 fallback: 이자비용 → CF 이자의지급)
                    other_loss = get_val_by_ids(by_id, ["dart_OtherLosses"], col_key) or 0
                    fin_cost = (get_val_by_ids(by_id, ["ifrs-full_FinanceCosts"], col_key)
                                or get_val_by_ids(by_id, ["ifrs-full_InterestExpense"], col_key)
                                or get_val_by_ids(by_id, ["ifrs-full_InterestPaidClassifiedAsFinancingActivities"], col_key)
                                or 0)
                    val = other_loss + fin_cost
                    if val:
                        cell.value = val

                elif formula == "depreciation":
                    # 감가상각비 (현금흐름표 간접법 조정항목에서)
                    # 컬럼 의미: 1Q/2Q/3Q=3개월, 4Q=연간 → 2Q/3Q는 누적 차분값 사용
                    cell.value = get_quarter_depreciation(by_id, col_key,
                                                          dart_data.get("cf_aids"))

                elif formula == "ebitda":
                    # EBITDA = 영업이익(3개월/연간) + 감가상각비(동일 기준)
                    op_income = get_val_by_ids(by_id, ["dart_OperatingIncomeLoss",
                                                       "ifrs-full_ProfitLossFromOperatingActivities"], col_key)
                    cf_aids = dart_data.get("cf_aids")
                    dep = get_quarter_depreciation(by_id, col_key, cf_aids)
                    # 감가상각비 미확보(None)이면 EBITDA도 공란 — 0 취급 금지
                    # (영업이익만으로 EBITDA를 기재하면 조용한 과소계상)
                    if op_income is not None and dep is not None:
                        cell.value = op_income + dep

    tmpl_wb.close()
    return ws


def write_fin_is_template_sheet(wb, dart_data, company_name):
    """금융회사 손익계산서 표준양식 템플릿"""
    if not os.path.exists(IS_TEMPLATE_PATH):
        return None

    tmpl_wb = load_workbook(IS_TEMPLATE_PATH)
    if "금융회사_손익계산서" not in tmpl_wb.sheetnames:
        tmpl_wb.close()
        return None
    tmpl_ws = tmpl_wb["금융회사_손익계산서"]

    ws = wb.create_sheet("손익계산서", 0)

    # 열 너비 복사
    for col_letter in [get_column_letter(i) for i in range(1, tmpl_ws.max_column + 1)]:
        if tmpl_ws.column_dimensions[col_letter].width:
            ws.column_dimensions[col_letter].width = tmpl_ws.column_dimensions[col_letter].width

    # 행 높이 복사
    for r in range(1, tmpl_ws.max_row + 1):
        if tmpl_ws.row_dimensions[r].height:
            ws.row_dimensions[r].height = tmpl_ws.row_dimensions[r].height

    # 셀 복사 (스타일 + 값)
    for row in tmpl_ws.iter_rows(min_row=1, max_row=tmpl_ws.max_row, max_col=tmpl_ws.max_column):
        for src_cell in row:
            dst_cell = ws.cell(row=src_cell.row, column=src_cell.column, value=src_cell.value)
            dst_cell.font = copy.copy(src_cell.font)
            dst_cell.fill = copy.copy(src_cell.fill)
            dst_cell.border = copy.copy(src_cell.border)
            dst_cell.alignment = copy.copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format

    by_id = dart_data["by_id"]

    for row_num, mapping in FIN_TEMPLATE_ROWS.items():
        for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
            cell = ws.cell(row=row_num, column=col_idx + 3)

            if mapping["type"] == "account":
                val = get_val_by_ids(by_id, mapping["ids"], col_key)
                if val is not None:
                    cell.value = val

    tmpl_wb.close()
    return ws


def write_ratio_template_sheet(wb, dart_data, company_name):
    """재무비율 시트 생성 — 표준양식 템플릿 기반"""
    if not os.path.exists(RATIO_TEMPLATE_PATH):
        print("  [경고] 재무비율 표준양식 파일 없음")
        return None

    tmpl_wb = load_workbook(RATIO_TEMPLATE_PATH)
    tmpl_ws = tmpl_wb[tmpl_wb.sheetnames[0]]
    max_col = tmpl_ws.max_column

    ws = wb.create_sheet("재무비율")

    # 열 너비 복사
    for col_letter in [get_column_letter(i) for i in range(1, max_col + 1)]:
        if tmpl_ws.column_dimensions[col_letter].width:
            ws.column_dimensions[col_letter].width = tmpl_ws.column_dimensions[col_letter].width

    # 셀 복사 (스타일 + 값)
    for row in tmpl_ws.iter_rows(min_row=1, max_row=tmpl_ws.max_row, max_col=max_col):
        for src_cell in row:
            dst = ws.cell(row=src_cell.row, column=src_cell.column, value=src_cell.value)
            dst.font = copy.copy(src_cell.font)
            dst.fill = copy.copy(src_cell.fill)
            dst.border = copy.copy(src_cell.border)
            dst.alignment = copy.copy(src_cell.alignment)
            dst.number_format = src_cell.number_format
    if tmpl_ws.row_dimensions:
        for r in range(1, tmpl_ws.max_row + 1):
            if tmpl_ws.row_dimensions[r].height:
                ws.row_dimensions[r].height = tmpl_ws.row_dimensions[r].height

    by_id = dart_data["by_id"]

    # 헬퍼: 특정 기간의 값 가져오기
    def val(ids, col_key):
        return get_val_by_ids(by_id, ids, col_key)

    # 비율 계산용 account_id 목록
    ID_REVENUE = ["ifrs-full_Revenue"]
    ID_COGS = ["ifrs-full_CostOfSales"]
    ID_GROSS = ["ifrs-full_GrossProfit"]
    ID_OP_INCOME = ["dart_OperatingIncomeLoss", "ifrs-full_ProfitLossFromOperatingActivities"]
    ID_CURRENT_ASSETS = ["ifrs-full_CurrentAssets"]
    ID_CURRENT_LIAB = ["ifrs-full_CurrentLiabilities"]
    ID_TOTAL_ASSETS = ["ifrs-full_Assets"]
    ID_TOTAL_LIAB = ["ifrs-full_Liabilities"]
    ID_EQUITY = ["ifrs-full_Equity"]
    ID_FIN_COST = ["ifrs-full_FinanceCosts", "ifrs-full_InterestExpense"]
    # 단기차입금: 엄브렐라 계정(단기차입금+유동성장기차입금 합계)이 있으면 그것만 사용,
    # 없으면 구성요소 합산 (이중계상 방지). OtherCurrentFinancialLiabilities는
    # 차입금 외 항목 포함 소지가 커서 제외.
    ID_ST_BORROW_UMBRELLA = "ifrs-full_CurrentBorrowingsAndCurrentPortionOfNoncurrentBorrowings"
    ID_ST_BORROW_COMPONENTS = ["ifrs-full_ShorttermBorrowings",
                                "ifrs-full_CurrentPortionOfLongtermBorrowings"]
    ID_LT_BORROW = ["ifrs-full_LongtermBorrowings", "ifrs-full_NoncurrentBorrowings",
                     "ifrs-full_NoncurrentPortionOfNoncurrentBondsIssued",
                     "ifrs-full_NoncurrentPortionOfNoncurrentLoansReceived",
                     "ifrs-full_OtherNoncurrentFinancialLiabilities"]
    # 이름 기반 차입금 매칭 (비표준 ID 대응)
    ST_BORROW_NAMES = {"단기차입금", "단기금융부채", "유동성장기부채", "유동성사채",
                        "단기차입금및유동성장기부채", "유동성장기차입금",
                        "유동성장기채무", "유동성장기차입금및사채"}
    LT_BORROW_NAMES = {"장기차입금", "장기금융부채", "사채", "장기차입금및사채",
                        "비유동차입금", "비유동사채", "사채및장기차입금"}

    def safe_div(a, b):
        if a is not None and b is not None and b != 0:
            return round(a / b * 100, 1)
        return None

    # 헤더 동적 갱신 (정적 템플릿 헤더 → TEMPLATE_COLUMNS 시점)
    _write_dynamic_header(ws)

    # 이전 기간 매핑 (증가율 계산용): 전년 동일 분기
    PREV_PERIOD = {}
    for col_key in TEMPLATE_COLUMNS:
        yr, q = col_key
        PREV_PERIOD[col_key] = (str(int(yr) - 1), q)

    for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
        col_num = col_idx + 3  # C열부터
        prev_key = PREV_PERIOD.get(col_key)

        revenue = val(ID_REVENUE, col_key)
        cogs = val(ID_COGS, col_key)
        gross = val(ID_GROSS, col_key)
        op_income = val(ID_OP_INCOME, col_key)
        cur_assets = val(ID_CURRENT_ASSETS, col_key)
        cur_liab = val(ID_CURRENT_LIAB, col_key)
        total_assets = val(ID_TOTAL_ASSETS, col_key)
        total_liab = val(ID_TOTAL_LIAB, col_key)
        equity = val(ID_EQUITY, col_key)
        fin_cost = val(ID_FIN_COST, col_key)
        cf_aids = dart_data.get("cf_aids")
        # 컬럼 의미: 1Q/2Q/3Q=3개월, 4Q=연간 → 2Q/3Q는 누적 차분값 사용
        dep = get_quarter_depreciation(by_id, col_key, cf_aids)

        # 차입금: 단기 + 장기 합산 — ① account_id 기반 + ② bs_merged 이름 기반 보충
        # ①만 쓰면 부분 누락 가능: 예) 삼성물산 by_id의 ShorttermBorrowings가 비어
        # 있고 값은 bs_merged에만 존재 → 단기차입금 누락. ②는 항상 수행하되,
        # ①에서 이미 잡힌 account_id(및 그 원본 aid)는 이중계상 방지를 위해 제외.
        st_borrow = 0
        lt_borrow = 0
        counted_ids = set()
        # 단기: 엄브렐라 계정 우선 — 있으면 구성요소는 스킵 (이중계상 방지)
        v_umb = val([ID_ST_BORROW_UMBRELLA], col_key)
        if v_umb is not None:
            st_borrow += v_umb
            counted_ids.add(ID_ST_BORROW_UMBRELLA)
            counted_ids.update(ID_ST_BORROW_COMPONENTS)
        else:
            for bid in ID_ST_BORROW_COMPONENTS:
                v = val([bid], col_key)
                if v is not None:
                    st_borrow += v
                    counted_ids.add(bid)
        for bid in ID_LT_BORROW:
            v = val([bid], col_key)
            if v is not None:
                lt_borrow += v
                counted_ids.add(bid)
        bs_merged = dart_data.get("bs_merged", {})
        bs_names = dart_data.get("bs_names", {})
        bs_cls = dart_data.get("bs_classification", {})
        bs_orig_aids_map = dart_data.get("bs_orig_aids", {})
        for caid, cvals in bs_merged.items():
            if col_key not in cvals:
                continue
            # account_id 기반 dedup: canonical/원본 aid가 이미 집계된 ID와 겹치면 스킵
            orig = bs_orig_aids_map.get(caid, {caid}) | {caid}
            if orig & counted_ids:
                continue
            cname = bs_names.get(caid, "").replace(" ", "")
            section = bs_cls.get(caid, "")
            v = parse_amount(cvals[col_key])
            if v is None or not isinstance(v, (int, float)):
                continue
            if cname in ST_BORROW_NAMES or (section == "유동부채" and cname in {"단기금융부채"}):
                st_borrow += v
                counted_ids |= orig
            elif cname in LT_BORROW_NAMES or (section == "비유동부채" and cname in {"장기금융부채"}):
                lt_borrow += v
                counted_ids |= orig
        total_borrow = st_borrow + lt_borrow if (st_borrow or lt_borrow) else None

        # 감가상각비 미확보(None)이면 EBITDA 공란 — 0 취급 금지 (조용한 과소계상 방지)
        if op_income is None or dep is None:
            ebitda = None
        else:
            ebitda = op_income + dep

        # row 3: 유동비율 = 유동자산 / 유동부채 × 100
        ws.cell(row=3, column=col_num, value=safe_div(cur_assets, cur_liab))
        # row 4: 부채비율 = 부채총계 / 자본총계 × 100
        ws.cell(row=4, column=col_num, value=safe_div(total_liab, equity))
        # row 5: 차입금의존도 = 총차입금 / 자산총계 × 100
        ws.cell(row=5, column=col_num, value=safe_div(total_borrow, total_assets))
        # row 6: 이자보상배율 = 영업이익 / 금융비용 (배)
        if op_income is not None and fin_cost is not None and fin_cost != 0:
            ws.cell(row=6, column=col_num, value=round(op_income / fin_cost, 1))
        # row 7: 자기자본비율 = 자본총계 / 자산총계 × 100
        ws.cell(row=7, column=col_num, value=safe_div(equity, total_assets))

        # row 9: 매출액증가율
        if prev_key and revenue is not None:
            prev_rev = val(ID_REVENUE, prev_key)
            if prev_rev and prev_rev != 0:
                ws.cell(row=9, column=col_num, value=round((revenue - prev_rev) / abs(prev_rev) * 100, 1))
        # row 10: 영업이익증가율
        if prev_key and op_income is not None:
            prev_op = val(ID_OP_INCOME, prev_key)
            if prev_op and prev_op != 0:
                ws.cell(row=10, column=col_num, value=round((op_income - prev_op) / abs(prev_op) * 100, 1))

        # row 12: 매출총이익률 = 매출총이익 / 매출액 × 100
        ws.cell(row=12, column=col_num, value=safe_div(gross, revenue))
        # row 13: 영업이익률 = 영업이익 / 매출액 × 100
        ws.cell(row=13, column=col_num, value=safe_div(op_income, revenue))
        # row 14: EBITDA마진율 = EBITDA / 매출액 × 100
        ws.cell(row=14, column=col_num, value=safe_div(ebitda, revenue))

    tmpl_wb.close()
    return ws


# ──────────────────────────────────────────────
# EBITDA 검증 및 근거
# ──────────────────────────────────────────────
# 손익계산서 표준양식(write_is_template_sheet) 행 위치
_IS_ROW_REVENUE = 2   # 매출액
_IS_ROW_OP = 8        # 영업이익
_IS_ROW_DEP = 15      # 감가상각비
_IS_ROW_EBITDA = 16   # EBITDA

# 근거 시트에 항상 표시할 감가상각비 구성요소 순서(라벨)
_DEP_COMPONENT_ORDER = ["유형자산감가상각비", "무형자산상각비",
                        "사용권자산감가상각비", "투자부동산감가상각비"]


def verify_ebitda(ws_is, dart_data):
    """손익계산서 시트의 EBITDA 산출을 검증하고 근거 데이터를 기간별로 모은다.

    검증 항목:
      - formula_ok: EBITDA(저장) == 영업이익 + 감가상각비 (재계산 ±1원 일치)
      - recon_ok:   채택 감가상각비 vs XBRL 구성요소 합 차이율 ≤ 5%

    반환: { col_key: {revenue, op, dep, ebitda_stored, ebitda_calc, margin,
                      comp_map, comp_sum, source, formula_ok, recon_ok, recon_diff_pct} }
    단위: 원 (ws_is와 동일).
    """
    breakdown = dart_data.get("depreciation_breakdown", {})
    results = OrderedDict()

    for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
        c = col_idx + 3

        def _num(r):
            v = ws_is.cell(row=r, column=c).value
            return v if isinstance(v, (int, float)) else None

        revenue = _num(_IS_ROW_REVENUE)
        op = _num(_IS_ROW_OP)
        dep = _num(_IS_ROW_DEP)
        ebitda_stored = _num(_IS_ROW_EBITDA)

        # 데이터가 전혀 없는 기간은 스킵
        if revenue is None and op is None and ebitda_stored is None:
            continue

        ebitda_calc = None
        if op is not None or dep is not None:
            ebitda_calc = (op or 0) + (dep or 0)
        margin = (ebitda_stored / revenue * 100) if (ebitda_stored is not None and revenue) else None

        bd = breakdown.get(col_key, {})
        source = bd.get("source")

        # XBRL 구성요소 분해는 연간(4Q) 기간에만 신뢰 가능.
        # 분기보고서 XBRL은 구성요소 태그가 누적/연간 컨텍스트로 보고되어
        # 당분기 누적 감가상각비와 합이 어긋남(분기 검증은 본질적으로 무의미).
        is_annual = (col_key[1] == "4Q")
        comps = (bd.get("components", []) or []) if is_annual else []
        comp_map = {x["label"]: x["value"] for x in comps}
        comp_sum = sum(comp_map.values()) if comp_map else None

        formula_ok = (ebitda_stored is not None and ebitda_calc is not None
                      and abs(ebitda_stored - ebitda_calc) <= 1)

        recon_diff_pct = None
        recon_ok = None
        if is_annual and dep and comp_sum:
            recon_diff_pct = abs(dep - comp_sum) / dep * 100
            recon_ok = recon_diff_pct <= 5.0

        results[col_key] = {
            "revenue": revenue, "op": op, "dep": dep,
            "ebitda_stored": ebitda_stored, "ebitda_calc": ebitda_calc, "margin": margin,
            "comp_map": comp_map, "comp_sum": comp_sum, "source": source,
            "formula_ok": formula_ok, "recon_ok": recon_ok, "recon_diff_pct": recon_diff_pct,
            "is_annual": is_annual,
        }
    return results


def write_ebitda_basis_sheet(wb, dart_data, company_name, ws_is):
    """EBITDA 검증 및 근거 데이터 시트 생성.

    손익계산서 시트(ws_is)의 값을 그대로 가져와 EBITDA 산출 체인을 보여주고,
    감가상각비를 XBRL 구성요소(유형/무형/사용권/투자부동산)로 분해해 근거로 제시한다.
    하단에 검증 결과(산식/구성요소 정합성)를 표시한다. 표시 단위: 백만원."""
    if ws_is is None:
        return None

    results = verify_ebitda(ws_is, dart_data)
    if not results:
        return None

    ws = wb.create_sheet("EBITDA_근거")

    # 스타일
    sec_fill = PatternFill("solid", fgColor="D6E4F0")
    sec_font = Font(bold=True, size=11)
    label_font = Font(size=10)
    bold_font = Font(bold=True, size=10)
    ok_fill = PatternFill("solid", fgColor="C6EFCE"); ok_font = Font(bold=True, size=10, color="006100")
    warn_fill = PatternFill("solid", fgColor="FFEB9C"); warn_font = Font(bold=True, size=10, color="9C6500")
    fail_fill = PatternFill("solid", fgColor="FFC7CE"); fail_font = Font(bold=True, size=10, color="9C0006")
    note_font = Font(size=9, italic=True, color="666666")

    cols = list(results.keys())   # 데이터 있는 기간만
    ncol = len(cols)

    def _mok(won):
        """원 → 백만원 정수 (반올림). None은 None."""
        return None if won is None else round(won / 1_000_000)

    # 제목
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2 + ncol)
    ws.cell(row=1, column=1, value=f"{company_name} EBITDA 검증 및 근거  _organized by CIB").font = Font(bold=True, size=14)
    ws.cell(row=2, column=2 + ncol, value="(단위: 백만원)").font = Font(size=9, italic=True)
    ws.cell(row=2, column=2 + ncol).alignment = Alignment(horizontal="right")

    # 기간 헤더
    hr = 3
    hc = ws.cell(row=hr, column=1, value="구분")
    hc.font = HEADER_FONT; hc.fill = HEADER_FILL; hc.alignment = Alignment(horizontal="center"); hc.border = THIN_BORDER
    ws.cell(row=hr, column=2).fill = HEADER_FILL; ws.cell(row=hr, column=2).border = THIN_BORDER
    for j, col_key in enumerate(cols):
        cell = ws.cell(row=hr, column=3 + j, value=_period_header_label(*col_key))
        cell.font = HEADER_FONT; cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center"); cell.border = THIN_BORDER

    row = hr + 1

    def section(title):
        nonlocal row
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2 + ncol)
        c = ws.cell(row=row, column=1, value=title)
        c.font = sec_font; c.fill = sec_fill
        for cc in range(1, 3 + ncol):
            ws.cell(row=row, column=cc).fill = sec_fill
            ws.cell(row=row, column=cc).border = THIN_BORDER
        row += 1

    def value_row(label, getter, bold=False, indent=False, numfmt="#,##0", pct=False):
        """getter(res) → 표시값(백만원 정수 또는 %). 라벨 + 기간별 값."""
        nonlocal row
        lc = ws.cell(row=row, column=1, value=("  " + label if indent else label))
        lc.font = bold_font if bold else label_font
        lc.border = THIN_BORDER
        ws.cell(row=row, column=2).border = THIN_BORDER
        for j, col_key in enumerate(cols):
            v = getter(results[col_key])
            cell = ws.cell(row=row, column=3 + j, value=v)
            cell.alignment = Alignment(horizontal="right")
            cell.border = THIN_BORDER
            cell.font = bold_font if bold else label_font
            if isinstance(v, (int, float)):
                cell.number_format = '0.0"%"' if pct else numfmt
        row += 1

    def text_row(label, getter):
        """getter(res) → (text, kind) kind∈{ok,warn,fail,None}. 검증/출처 행."""
        nonlocal row
        lc = ws.cell(row=row, column=1, value=label)
        lc.font = label_font; lc.border = THIN_BORDER
        ws.cell(row=row, column=2).border = THIN_BORDER
        for j, col_key in enumerate(cols):
            text, kind = getter(results[col_key])
            cell = ws.cell(row=row, column=3 + j, value=text)
            cell.alignment = Alignment(horizontal="center")
            cell.border = THIN_BORDER
            if kind == "ok":
                cell.fill = ok_fill; cell.font = ok_font
            elif kind == "warn":
                cell.fill = warn_fill; cell.font = warn_font
            elif kind == "fail":
                cell.fill = fail_fill; cell.font = fail_font
            else:
                cell.font = label_font
        row += 1

    # Ⅰ. EBITDA 산출
    section("Ⅰ. EBITDA 산출")
    value_row("매출액", lambda r: _mok(r["revenue"]))
    value_row("영업이익 (A)", lambda r: _mok(r["op"]))
    value_row("감가상각비 (B)", lambda r: _mok(r["dep"]))
    value_row("EBITDA (= A + B)", lambda r: _mok(r["ebitda_stored"]), bold=True)
    value_row("EBITDA 마진율", lambda r: round(r["margin"], 1) if r["margin"] is not None else None, pct=True)

    # Ⅱ. 감가상각비 근거 (구성요소)
    section("Ⅱ. 감가상각비 근거 (XBRL 구성요소)")
    for comp_label in _DEP_COMPONENT_ORDER:
        value_row(comp_label, lambda r, _l=comp_label: _mok(r["comp_map"].get(_l)), indent=True)
    value_row("구성요소 합계 (C)", lambda r: _mok(r["comp_sum"]), bold=True)
    text_row("감가상각비 채택 출처", lambda r: (r["source"] or "—", None))

    # Ⅲ. 검증
    section("Ⅲ. 검증")

    def _formula_check(r):
        if r["formula_ok"]:
            return ("✓ 일치", "ok")
        if r["ebitda_stored"] is None or r["ebitda_calc"] is None:
            return ("—", None)
        return ("✗ 불일치", "fail")
    text_row("EBITDA 산식 (B+A=EBITDA)", _formula_check)

    def _recon_check(r):
        if r["recon_ok"] is None:
            if not r["is_annual"]:
                return ("— (분기 제외)", None)
            return ("— (구성요소 없음)", None)
        diff = r["recon_diff_pct"]
        if r["recon_ok"]:
            return (f"✓ 차이 {diff:.1f}%", "ok")
        return (f"⚠ 차이 {diff:.1f}%", "warn")
    text_row("채택값 vs 구성합 (B≈C)", _recon_check)

    # 주석
    row += 1
    notes = [
        "※ EBITDA = 영업이익 + 감가상각비(현금흐름표 간접법 조정항목 기준, 대손상각비 제외).",
        "※ 감가상각비 채택값(B)은 사업보고서 본문 주석(현금흐름표 조정항목 / 자산별 변동표)을 우선 채택하고, "
        "본문 미확보 시에만 XBRL 합산태그 값을 사용함(보고서별 태깅 편차로 구성요소가 누락되는 사례가 있어 본문 우선).",
        "※ 분기(1Q/2Q/3Q) 컬럼은 3개월 기준: 2Q/3Q 감가상각비는 누적값에서 직전 분기 누적을 차감한 3개월 값임.",
        "※ 구성요소(Ⅱ)는 XBRL 표준태그(유형:DepreciationPropertyPlantAndEquipment, 무형:AmortisationIntangibleAssets,",
        "   사용권:DepreciationRightofuseAssets, 투자부동산:DepreciationInvestmentProperty)에서 연결·비누계 최대값을 추출한 근거값.",
        "※ 채택값(B)과 구성합(C)의 차이는 출처(본문 표 vs XBRL 태그) 차이에 기인하며 5% 이내면 정합으로 판정.",
        "※ 구성요소 분해·정합검증은 연간(년말) 기간에만 적용. 분기보고서 XBRL은 구성요소가 누적/연간 컨텍스트로",
        "   보고되어 당분기 누적 감가상각비와 합이 어긋나므로 제외함(분기는 EBITDA 산출 체인만 표시).",
    ]
    for note in notes:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2 + ncol)
        ws.cell(row=row, column=1, value=note).font = note_font
        row += 1

    # 열 너비
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 2
    for j in range(ncol):
        ws.column_dimensions[get_column_letter(3 + j)].width = 13
    ws.freeze_panes = "C4"

    # 검증 요약 (콘솔 출력용 반환)
    n_formula_ok = sum(1 for r in results.values() if r["formula_ok"])
    n_recon = sum(1 for r in results.values() if r["recon_ok"] is not None)
    n_recon_ok = sum(1 for r in results.values() if r["recon_ok"])
    return {"sheet": ws, "periods": len(results),
            "formula_ok": n_formula_ok, "recon_total": n_recon, "recon_ok": n_recon_ok}


def write_bs_template_sheet(wb, dart_data, company_name):
    """재무상태표 시트 동적 생성 — 회사별 계정과목 그대로 표시"""
    if not os.path.exists(BS_TEMPLATE_PATH):
        print("  [경고] 재무상태표 표준양식 파일 없음, 기본 형식 사용")
        return None

    tmpl_wb = load_workbook(BS_TEMPLATE_PATH)
    tmpl_ws = tmpl_wb["양식"]
    max_col = tmpl_ws.max_column

    ws = wb.create_sheet("재무상태표", 1)

    # 열 너비 복사
    for col_letter in [get_column_letter(i) for i in range(1, max_col + 1)]:
        if tmpl_ws.column_dimensions[col_letter].width:
            ws.column_dimensions[col_letter].width = tmpl_ws.column_dimensions[col_letter].width

    bs_merged = dart_data["bs_merged"]
    bs_names = dart_data["bs_names"]
    bs_orders = dart_data["bs_orders"]
    bs_classification = dart_data["bs_classification"]
    bs_orig_aids = dart_data.get("bs_orig_aids", {})

    is_financial = dart_data.get("bs_is_financial", False)

    # ── 항목 분류 ──
    section_headers = {}   # section_name → (name, values)
    totals = {}            # canonical_aid → (name, values)
    if is_financial:
        data_items = {"자산": [], "부채": [], "자본": []}
    else:
        data_items = {"유동자산": [], "비유동자산": [], "유동부채": [], "비유동부채": [], "자본": []}

    for canonical_aid, values in bs_merged.items():
        name = bs_names.get(canonical_aid, canonical_aid)
        ord_val = bs_orders.get(canonical_aid, 999)

        # 원본 aid 확인 (이름병합으로 canonical이 달라진 경우)
        orig_aids = bs_orig_aids.get(canonical_aid, {canonical_aid}) | {canonical_aid}

        if orig_aids & BS_SECTION_HEADER_IDS:
            for oid in orig_aids & BS_SECTION_HEADER_IDS:
                section_headers[BS_SECTION_MARKERS[oid]] = (name, values)
        elif orig_aids & BS_TOTAL_IDS:
            for oid in orig_aids & BS_TOTAL_IDS:
                totals[oid] = (name, values)
        else:
            section = bs_classification.get(canonical_aid)
            if section and section in data_items:
                data_items[section].append((name, values, ord_val, canonical_aid))

    # 섹션 내 ord 순서 정렬
    for section in data_items:
        data_items[section].sort(key=lambda x: x[2])

    # ── 스타일 참조 (템플릿에서 추출) ──
    # row 1: 헤더, row 2: 섹션헤더[유동자산], row 3: 데이터행, row 28: 합계행
    STYLE_HEADER = 1
    STYLE_SECTION = 2
    STYLE_DATA = 3
    STYLE_TOTAL = 28

    bs_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    def apply_row_style(dst_row, style_src_row):
        if tmpl_ws.row_dimensions[style_src_row].height:
            ws.row_dimensions[dst_row].height = tmpl_ws.row_dimensions[style_src_row].height
        for col in range(1, max_col + 1):
            src = tmpl_ws.cell(row=style_src_row, column=col)
            dst = ws.cell(row=dst_row, column=col)
            dst.font = copy.copy(src.font)
            dst.fill = copy.copy(src.fill)
            dst.border = bs_border
            dst.alignment = copy.copy(src.alignment)
            dst.number_format = src.number_format

    def fill_values(row, values):
        for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
            val = parse_amount(values.get(col_key))
            if val is not None:
                ws.cell(row=row, column=col_idx + 3, value=val)

    # ── 시트 작성 ──
    out_row = 1

    # 행 번호 추적 (검증 수식용)
    section_header_rows = {}   # "유동자산" → row
    section_data_rows = {}     # "유동자산" → [row, row, ...]
    section_idx_to_row = {}    # "유동자산" → {item_idx: xlsx_row} (검증 제외 계산용)
    section_period_exclusions = {}  # "유동자산" → {period_key: {xlsx_row, ...}} (기간별 검증 제외)
    total_rows = {}            # "ifrs-full_Assets" → row
    equity_parent_row = None   # 지배기업 소유주지분 행
    equity_child_rows = []     # 자본 하위항목 행 (비지배지분/지배기업소유주지분 제외)

    def _detect_parent_indices(items):
        """같은 섹션 내 부모 행 자동 감지.
        - 자식 ≥3 케이스: 가장 최근 기간만 검사 (보수적, ±0.5%)
        - 자식 =2 케이스: 모든 기간 검사 (정확 일치 ±0.01%) — HL D&I 등 자식 2개 패턴 대응
        items: data_items[key] = [(name, values, ord, aid), ...]
        return: set of parent row indices (검증 sum에서 제외)."""
        if not items:
            return set()
        n = len(items)
        all_periods = set()
        for it in items:
            all_periods.update(it[1].keys())
        if not all_periods:
            return set()
        sorted_periods = sorted(all_periods, key=lambda p: (int(p[0]), p[1]), reverse=True)
        recent = sorted_periods[0]

        parents = set()
        consumed = set()

        def _relationship_holds(i, j_end, period):
            """i를 부모, [i+1..j_end] 범위를 자식으로 보고 period에서 관계 성립 여부."""
            v_i = parse_amount(items[i][1].get(period))
            if not isinstance(v_i, (int, float)) or v_i <= 0:
                return False
            cs = 0
            cc = 0
            for jj in range(i + 1, j_end + 1):
                v_j = parse_amount(items[jj][1].get(period))
                if isinstance(v_j, (int, float)):
                    cs += v_j
                    cc += 1
            if cc < 2 or cs <= 0:
                return False
            return abs(cs - v_i) / abs(v_i) < 0.005

        def _leaf_like_in_other_periods(i, parent_val):
            """i 행의 다른 기간 값 중 parent_val 대비 절반 미만인 leaf-like 값이 존재하면 True.
            시간 가변 행(umbrella ↔ leaf) 방지용 — 전역 parent 마킹 억제."""
            for p in sorted_periods[1:]:  # recent 제외
                v = parse_amount(items[i][1].get(p))
                if isinstance(v, (int, float)) and v > 0 and v < abs(parent_val) * 0.5:
                    return True
            return False

        # 1단계: 자식 ≥3 케이스 — 가장 최근 기간만
        for i in range(n):
            if i in consumed:
                continue
            v_i = parse_amount(items[i][1].get(recent))
            if not isinstance(v_i, (int, float)) or v_i <= 0:
                continue
            cumsum = 0
            child_count = 0
            for j in range(i + 1, min(i + 20, n)):
                if j in consumed:
                    break
                v_j = parse_amount(items[j][1].get(recent))
                if isinstance(v_j, (int, float)):
                    cumsum += v_j
                    child_count += 1
                    if child_count >= 3 and cumsum > 0 and \
                       abs(cumsum - v_i) / abs(v_i) < 0.005:
                        # 시간 가변 방지: 다른 기간에서 leaf-like 값이 있으면 전역 마킹 skip
                        # (그 기간엔 per-period 제외로 Step 1이 처리)
                        if not _leaf_like_in_other_periods(i, v_i):
                            parents.add(i)
                            consumed.update(range(i, j + 1))
                        break

        # 2단계: 자식 =2 케이스 — 가장 최근 기간만 (회귀 방지)
        for i in range(n):
            if i in parents or i in consumed:
                continue
            v_i = parse_amount(items[i][1].get(recent))
            if not isinstance(v_i, (int, float)) or v_i <= 0:
                continue
            children_sum = 0
            children_indices = []
            for j in range(i + 1, min(i + 5, n)):
                if j in consumed:
                    break
                v_j = parse_amount(items[j][1].get(recent))
                if isinstance(v_j, (int, float)):
                    children_sum += v_j
                    children_indices.append(j)
                    if len(children_indices) == 2:
                        break
            if len(children_indices) == 2 and children_sum > 0:
                ratio = abs(children_sum - v_i) / abs(v_i)
                if ratio < 0.00001:
                    parents.add(i)
                    consumed.update([i] + children_indices)

        # 3단계: 가장 최근 기간에 값이 없는 행(과거 전용) — 그 행의 값 있는 기간에서 검사
        # HDC [장기매입채무 및 기타비유동채무]처럼 2024 이전에만 보고된 부모 대응
        # HL D&I 2022처럼 자식 2개 패턴도 지원
        # NOTE: Phase 1의 consumed 집합을 공유하지 않음 (서로 다른 기간 기반이므로)
        for i in range(n):
            if i in parents:
                continue
            v_recent = parse_amount(items[i][1].get(recent))
            if isinstance(v_recent, (int, float)):
                continue  # 최근 값 있음 = 1/2단계 스코프
            # 값 있는 가장 최근 기간 찾기 (recent 제외)
            for tp in sorted_periods[1:]:
                v_i = parse_amount(items[i][1].get(tp))
                if not isinstance(v_i, (int, float)) or v_i <= 0:
                    continue
                # 자식 ≥3 + 0.5% 또는 자식 =2 + 0.00001% 정확 일치
                cumsum = 0
                child_count = 0
                for j in range(i + 1, min(i + 20, n)):
                    v_j = parse_amount(items[j][1].get(tp))
                    if isinstance(v_j, (int, float)):
                        cumsum += v_j
                        child_count += 1
                        if cumsum > 0:
                            ratio = abs(cumsum - v_i) / abs(v_i)
                            if (child_count >= 3 and ratio < 0.005) or \
                               (child_count == 2 and ratio < 0.00001):
                                parents.add(i)
                                break
                break  # 이 행 처리 완료 (첫 값 있는 기간만 사용)
        return parents

    # 헤더행 (구 분, 2025년말, ...)
    apply_row_style(out_row, STYLE_HEADER)
    for col in range(1, max_col + 1):
        ws.cell(row=out_row, column=col, value=tmpl_ws.cell(row=1, column=col).value)
    # 헤더 동적 갱신은 반드시 템플릿 헤더 복사 이후 수행 (정적 라벨이 동적 라벨을
    # 덮어쓰던 버그 수정). A/B열(구 분 등)은 그대로 두고 C열부터만 갱신.
    _write_dynamic_header(ws, header_row=out_row, start_col=3)
    out_row += 1

    # 출력 순서 정의
    if is_financial:
        output_plan = [
            ("data_only", "자산"),
            ("total", "ifrs-full_Assets"),
            ("data_only", "부채"),
            ("total", "ifrs-full_Liabilities"),
            ("data_only", "자본"),
            ("total", "ifrs-full_Equity"),
            ("total", "ifrs-full_EquityAndLiabilities"),
        ]
    else:
        output_plan = [
            ("section", "유동자산"),
            ("section", "비유동자산"),
            ("total", "ifrs-full_Assets"),
            ("section", "유동부채"),
            ("section", "비유동부채"),
            ("total", "ifrs-full_Liabilities"),
            ("data_only", "자본"),
            ("total", "ifrs-full_Equity"),
            ("total", "ifrs-full_EquityAndLiabilities"),
        ]

    for block_type, key in output_plan:
        if block_type == "section":
            # 섹션 헤더 (예: [유동자산])
            if key in section_headers:
                name, values = section_headers[key]
                apply_row_style(out_row, STYLE_SECTION)
                ws.cell(row=out_row, column=2, value=f"[{name}]")
                fill_values(out_row, values)
                section_header_rows[key] = out_row
                section_data_rows[key] = []
                out_row += 1

            # 데이터 항목 (섹션 내에서만 이름 중복 체크)
            # 부모 행 자동 감지 (자식 합과 ±1% 일치 → 부모는 검증 sum에서 제외)
            section_items = data_items.get(key, [])
            parent_indices = _detect_parent_indices(section_items)
            section_names = set()
            has_cash = False
            has_deposits = False
            section_idx_to_row[key] = {}
            for idx, (name, values, ord_val, canonical_aid) in enumerate(section_items):
                clean = name.replace(" ", "").strip()
                if clean in section_names:
                    continue
                apply_row_style(out_row, STYLE_DATA)
                label = name if name.startswith("ㆍ") else f"ㆍ{name}"
                if idx in parent_indices:
                    label += " ※합계"  # 부모 행 시각적 표시
                ws.cell(row=out_row, column=2, value=label)
                fill_values(out_row, values)
                section_names.add(clean)
                # 부모 행은 검증 sum에서 제외 (자식들이 이미 합계 = 부모)
                if key in section_data_rows and idx not in parent_indices:
                    section_data_rows[key].append(out_row)
                    section_idx_to_row[key][idx] = out_row
                out_row += 1

                # (현금및단기금융상품합계) 삽입 판정
                if key == "유동자산":
                    orig_aids = bs_orig_aids.get(canonical_aid, {canonical_aid}) | {canonical_aid}
                    if orig_aids & BS_CASH_IDS:
                        has_cash = True
                    if orig_aids & BS_DEPOSIT_IDS or name.replace(" ", "") in BS_DEPOSIT_NAMES:
                        has_deposits = True
                    if has_cash and has_deposits:
                        # 합계행 삽입 (검증 대상 아님 — data_rows에 추가 안 함)
                        apply_row_style(out_row, STYLE_DATA)
                        ws.cell(row=out_row, column=2, value="(현금및단기금융상품합계)")
                        for col_idx, col_key in enumerate(TEMPLATE_COLUMNS):
                            c = get_val_by_ids(dart_data["by_id"], list(BS_CASH_IDS), col_key)
                            d = get_val_by_ids(dart_data["by_id"], list(BS_DEPOSIT_IDS), col_key)
                            total = (c or 0) + (d or 0)
                            if c is not None or d is not None:
                                ws.cell(row=out_row, column=col_idx + 3, value=total)
                        out_row += 1
                        has_cash = False  # 한 번만 삽입

        elif block_type == "data_only":
            # 자본: 섹션 헤더 없이 데이터만
            section_names = set()
            for name, values, ord_val, canonical_aid in data_items.get(key, []):
                clean = name.replace(" ", "").strip()
                if clean in section_names:
                    continue
                apply_row_style(out_row, STYLE_DATA)
                label = name if name.startswith("ㆍ") else f"ㆍ{name}"
                ws.cell(row=out_row, column=2, value=label)
                fill_values(out_row, values)
                section_names.add(clean)

                # 자본 항목 행 추적 (지배기업소유주지분 검증용)
                # 첫 매칭만 parent로 고정 → 잘못된 ID 오염으로 인한 덮어쓰기 방지
                # 패턴 substring 매칭 → 라벨 변형 대부분 커버
                if key == "자본":
                    orig = bs_orig_aids.get(canonical_aid, {canonical_aid}) | {canonical_aid}
                    is_parent = False
                    if equity_parent_row is None:
                        # ID 매칭 우선
                        if "ifrs-full_EquityAttributableToOwnersOfParent" in orig:
                            is_parent = True
                        else:
                            # 라벨 패턴 매칭 (substring)
                            for pat in ("지배기업소유주지분", "지배주주지분",
                                        "지배기업의소유주에게귀속되는지분",
                                        "지배기업의소유주에게귀속되는자본",
                                        "지배기업주주지분", "지배회사소유주지분",
                                        "지배기업의소유주지분",
                                        "지배기업소유주에게귀속되는지분",
                                        "지배기업소유주에게귀속되는자본"):
                                if pat in clean:
                                    is_parent = True
                                    break
                    if is_parent:
                        equity_parent_row = out_row
                    elif clean not in {"비지배지분", "비지배주주지분"}:
                        equity_child_rows.append(out_row)

                out_row += 1

        elif block_type == "total":
            if key in totals:
                name, values = totals[key]
                apply_row_style(out_row, STYLE_TOTAL)
                ws.cell(row=out_row, column=2, value=name)
                fill_values(out_row, values)
                total_rows[key] = out_row
                out_row += 1

    item_count = out_row - 2  # 헤더 제외

    # ── 검증 행: 엑셀 수식으로 표시 (F2로 참조 확인 가능) ──
    out_row += 1  # 빈 행
    apply_row_style(out_row, STYLE_SECTION)
    ws.cell(row=out_row, column=2, value="[검증 — 차이가 0이 아니면 확인 필요]")
    out_row += 1

    validation_fmt = '#,##0;-#,##0;"-"'

    def _col_letter(col_idx):
        """TEMPLATE_COLUMNS 인덱스(0-based) → 엑셀 열 문자 (C, D, E, ...)"""
        return get_column_letter(col_idx + 3)

    def _sum_formula(col_l, rows):
        """개별 셀 참조를 +로 연결한 수식 (비연속 행 대응)"""
        if not rows:
            return "0"
        return "+".join(f"{col_l}{r}" for r in rows)

    def write_formula_row(label, formula_fn):
        """검증 수식 행 작성. formula_fn(col_letter) → 수식 문자열 또는 None"""
        nonlocal out_row
        apply_row_style(out_row, STYLE_DATA)
        ws.cell(row=out_row, column=2, value=label)
        for col_idx in range(len(TEMPLATE_COLUMNS)):
            col_l = _col_letter(col_idx)
            formula = formula_fn(col_l)
            if formula:
                cell = ws.cell(row=out_row, column=col_idx + 3, value=f"={formula}")
                cell.number_format = validation_fmt
        out_row += 1

    # ── 기간별 검증 제외 사전 계산 (엄브렐라 계정 자동 감지) ──
    # 특정 기간에서만 subtotal로 보고되는 행을 찾아 해당 기간 검증 sum에서 제외.
    # 안전장치: 엑셀 수식이 정확히 0이 되는 경우에만 제외 (False Positive 방지).
    for section in ["유동자산", "비유동자산", "유동부채", "비유동부채"]:
        if section not in section_header_rows or section not in section_headers:
            continue
        hdr_name, hdr_values = section_headers[section]
        section_items = data_items.get(section, [])
        idx_row_map = section_idx_to_row.get(section, {})
        if not idx_row_map:
            continue
        data_idxs = list(idx_row_map.keys())
        period_excl = {}
        for period_key, hdr_val in hdr_values.items():
            hdr_val_num = parse_amount(hdr_val)
            if not isinstance(hdr_val_num, (int, float)):
                continue
            cur_sum = 0
            row_vals = []  # (idx, value, is_umbrella, xlsx_row)
            for idx in data_idxs:
                _, vals, _, canonical_aid = section_items[idx]
                v = parse_amount(vals.get(period_key))
                if isinstance(v, (int, float)):
                    cur_sum += v
                    orig = bs_orig_aids.get(canonical_aid, {canonical_aid}) | {canonical_aid}
                    is_umbrella = bool(orig & BS_UMBRELLA_IDS)
                    row_vals.append((idx, v, is_umbrella, idx_row_map[idx]))
            diff = cur_sum - hdr_val_num
            if abs(diff) < 1:
                continue
            # 1순위: 엄브렐라 행 단일 정확 매칭
            chosen = None
            for idx, v, is_um, xr in row_vals:
                if is_um and abs(v - diff) < 1:
                    chosen = [xr]
                    break
            # 2순위: 엄브렐라 행 2개 조합 정확 매칭 (드문 케이스 대비)
            if chosen is None:
                umb_rows = [(v, xr) for _, v, is_um, xr in row_vals if is_um]
                for i in range(len(umb_rows)):
                    for j in range(i + 1, len(umb_rows)):
                        if abs(umb_rows[i][0] + umb_rows[j][0] - diff) < 1:
                            chosen = [umb_rows[i][1], umb_rows[j][1]]
                            break
                    if chosen:
                        break
            if chosen:
                period_excl[period_key] = set(chosen)
        if period_excl:
            section_period_exclusions[section] = period_excl

    # ── 금융지주회사 감지 (한화처럼 금융업/보험/특별계정 계정이 비유동에 혼재) ──
    # 감지되면 비유동 섹션 검증 및 자산/부채 총계-(유동+비유동) 검증을 생략.
    # 비유동자산/부채 섹션에 "금융업자산" 또는 "금융업부채"가 존재하는지로 판단.
    is_financial_holding = False
    for section_key, scanned_rows in section_data_rows.items():
        if section_key not in ("비유동자산", "비유동부채"):
            continue
        for r in scanned_rows:
            lab = ws.cell(row=r, column=2).value
            if lab and ("금융업자산" in str(lab) or "금융업부채" in str(lab)):
                is_financial_holding = True
                break
        if is_financial_holding:
            break

    # 1) 섹션별 하위합계 검증: 유동자산, 비유동자산, 유동부채, 비유동부채
    for section in ["유동자산", "비유동자산", "유동부채", "비유동부채"]:
        if section not in section_header_rows or not section_data_rows.get(section):
            continue
        # 금융지주회사: 비유동 섹션은 금융업/보험 계정 혼재로 검증 불가 → 메모만 표시
        if is_financial_holding and section in ("비유동자산", "비유동부채"):
            apply_row_style(out_row, STYLE_DATA)
            ws.cell(row=out_row, column=2,
                    value=f"ㆍ{section}: 공시 - 하위합계 (금융지주회사 — 금융업/보험/특별계정 혼재로 검증 생략)")
            out_row += 1
            continue
        hdr_row = section_header_rows[section]
        d_rows = section_data_rows[section]
        section_excl = section_period_exclusions.get(section, {})

        def _formula(col_l, hr=hdr_row, dr=d_rows, excl=section_excl, _ws=ws):
            col_idx = column_index_from_string(col_l)
            hdr_val = _ws.cell(row=hr, column=col_idx).value
            if not isinstance(hdr_val, (int, float)):
                return None  # 섹션 헤더 값 없으면 검증 스킵
            tmpl_idx = col_idx - 3
            exclude_rows = set()
            if 0 <= tmpl_idx < len(TEMPLATE_COLUMNS):
                exclude_rows = excl.get(TEMPLATE_COLUMNS[tmpl_idx], set())
            filtered = [r for r in dr if r not in exclude_rows]
            return f"{col_l}{hr}-({_sum_formula(col_l, filtered)})"

        write_formula_row(f"ㆍ{section}: 공시 - 하위합계", _formula)

    # 2) 지배기업 소유주지분 하위합계 검증
    # parent 셀이 None인 컬럼은 검증 식 생략 (false negative 방지)
    # 기간별 duplicate 감지 (자본금=보통주+우선주, 기타자본=기타자본조정 등):
    #   diff와 정확히 일치하는 단일/2개 행을 자동 제외 (False Positive 방지: 정확 일치만)
    equity_period_excl = {}
    if equity_parent_row and equity_child_rows:
        for tmpl_idx in range(len(TEMPLATE_COLUMNS)):
            col_excel = tmpl_idx + 3
            parent_v = ws.cell(row=equity_parent_row, column=col_excel).value
            if not isinstance(parent_v, (int, float)):
                continue
            cur_sum = 0
            row_vals = []  # (xlsx_row, value)
            for r in equity_child_rows:
                v = ws.cell(row=r, column=col_excel).value
                if isinstance(v, (int, float)):
                    cur_sum += v
                    row_vals.append((r, v))
            diff = cur_sum - parent_v
            if abs(diff) < 1:
                continue
            # 1순위: 단일 행 정확 매칭
            chosen = None
            single = [r for r, v in row_vals if abs(v - diff) < 1]
            if len(single) == 1:
                chosen = [single[0]]
            # 2순위: 2개 행 조합 정확 매칭
            if chosen is None:
                for i in range(len(row_vals)):
                    for j in range(i + 1, len(row_vals)):
                        if abs(row_vals[i][1] + row_vals[j][1] - diff) < 1:
                            chosen = [row_vals[i][0], row_vals[j][0]]
                            break
                    if chosen:
                        break
            # 3순위: 3개 행 조합 정확 매칭 (HL D&I 구 시기 자본금+자기주식+기타자본조정 케이스)
            if chosen is None and len(row_vals) <= 20:  # 조합 수 억제
                for i in range(len(row_vals)):
                    for j in range(i + 1, len(row_vals)):
                        for k in range(j + 1, len(row_vals)):
                            s3 = row_vals[i][1] + row_vals[j][1] + row_vals[k][1]
                            if abs(s3 - diff) < 1:
                                chosen = [row_vals[i][0], row_vals[j][0], row_vals[k][0]]
                                break
                        if chosen:
                            break
                    if chosen:
                        break
            if chosen:
                equity_period_excl[TEMPLATE_COLUMNS[tmpl_idx]] = set(chosen)

        def _formula_ep(col_l, pr=equity_parent_row, cr=equity_child_rows, excl=equity_period_excl, _ws=ws):
            col_idx = column_index_from_string(col_l)
            parent_val = _ws.cell(row=pr, column=col_idx).value
            if not isinstance(parent_val, (int, float)):
                return None  # parent 값 없으면 검증 식 생성 안 함
            tmpl_idx = col_idx - 3
            exclude_rows = set()
            if 0 <= tmpl_idx < len(TEMPLATE_COLUMNS):
                exclude_rows = excl.get(TEMPLATE_COLUMNS[tmpl_idx], set())
            filtered = [r for r in cr if r not in exclude_rows]
            return f"{col_l}{pr}-({_sum_formula(col_l, filtered)})"

        write_formula_row("ㆍ지배기업소유주지분: 공시 - 하위합계", _formula_ep)

    def _all_have_values(rows, col_idx, _ws=ws):
        """주어진 행들이 해당 컬럼에 모두 숫자값이 있는지 확인."""
        for r in rows:
            v = _ws.cell(row=r, column=col_idx).value
            if not isinstance(v, (int, float)):
                return False
        return True

    # 3) 자산총계 - (유동자산 + 비유동자산)
    if is_financial_holding:
        apply_row_style(out_row, STYLE_DATA)
        ws.cell(row=out_row, column=2,
                value="ㆍ자산총계 - (유동+비유동) (금융지주회사 — 검증 생략)")
        out_row += 1
    elif "ifrs-full_Assets" in total_rows and "유동자산" in section_header_rows and "비유동자산" in section_header_rows:
        ar = total_rows["ifrs-full_Assets"]
        car = section_header_rows["유동자산"]
        ncar = section_header_rows["비유동자산"]

        def _formula_a(col_l, a=ar, ca=car, nca=ncar):
            col_idx = column_index_from_string(col_l)
            if not _all_have_values([a, ca, nca], col_idx):
                return None
            return f"{col_l}{a}-{col_l}{ca}-{col_l}{nca}"

        write_formula_row("ㆍ자산총계 - (유동+비유동)", _formula_a)

    # 4) 부채총계 - (유동부채 + 비유동부채)
    if is_financial_holding:
        apply_row_style(out_row, STYLE_DATA)
        ws.cell(row=out_row, column=2,
                value="ㆍ부채총계 - (유동+비유동) (금융지주회사 — 검증 생략)")
        out_row += 1
    elif "ifrs-full_Liabilities" in total_rows and "유동부채" in section_header_rows and "비유동부채" in section_header_rows:
        lr = total_rows["ifrs-full_Liabilities"]
        clr = section_header_rows["유동부채"]
        nclr = section_header_rows["비유동부채"]

        def _formula_l(col_l, l=lr, cl=clr, ncl=nclr):
            col_idx = column_index_from_string(col_l)
            if not _all_have_values([l, cl, ncl], col_idx):
                return None
            return f"{col_l}{l}-{col_l}{cl}-{col_l}{ncl}"

        write_formula_row("ㆍ부채총계 - (유동+비유동)", _formula_l)

    # 5) 자산총계 - (부채총계 + 자본총계)
    if all(k in total_rows for k in ["ifrs-full_Assets", "ifrs-full_Liabilities", "ifrs-full_Equity"]):
        ar = total_rows["ifrs-full_Assets"]
        lr = total_rows["ifrs-full_Liabilities"]
        er = total_rows["ifrs-full_Equity"]

        def _formula_bal(col_l, a=ar, l=lr, e=er):
            col_idx = column_index_from_string(col_l)
            if not _all_have_values([a, l, e], col_idx):
                return None
            return f"{col_l}{a}-{col_l}{l}-{col_l}{e}"

        write_formula_row("ㆍ자산총계 - (부채총계+자본총계)", _formula_bal)

    # 데이터 출처(연결/별도) 혼재 안내: 일부 분기만 별도(OFS)로 대체된 경우 명시
    fs_div_used = dart_data.get("fs_div_used", {})
    ofs_periods = sorted(k for k, v in fs_div_used.items() if v == "OFS")
    if ofs_periods and any(v == "CFS" for v in fs_div_used.values()):
        out_row += 1
        apply_row_style(out_row, STYLE_DATA)
        labels = ", ".join(f"{y} {q}" for y, q in ofs_periods)
        ws.cell(row=out_row, column=2,
                value=f"※ 출처 주의: {labels}는 연결(CFS) 미공시로 별도(OFS) 재무제표 사용 — 타 분기(연결)와 비교 시 유의")
        out_row += 1

    tmpl_wb.close()
    return ws, item_count


# ──────────────────────────────────────────────
# 메인
# ──────────────────────────────────────────────
def main():
    print("=" * 55)
    print("  한국 상장사 재무데이터 엑셀 변환기 (DART API) _organized by CIB")
    print("  분기별 4개년 + 손익계산서 표준양식")
    print("=" * 55)

    if len(sys.argv) > 1:
        company_name = " ".join(sys.argv[1:]).strip()
    else:
        company_name = input("\n회사명을 입력하세요: ").strip()
    if not company_name:
        print("회사명을 입력해주세요.")
        return

    print("\n[1/3] 기업코드 조회")
    corps = load_corp_codes()
    matched_name, corp_info = find_corp_code(corps, company_name)
    if not corp_info:
        print(f"'{company_name}'에 해당하는 기업을 찾을 수 없습니다.")
        return

    corp_code = corp_info["corp_code"]
    company_name = matched_name

    # TEMPLATE_COLUMNS에서 연도 추출 (최근 4개년, 오름차순)
    years = sorted(set(yr for yr, _ in TEMPLATE_COLUMNS))
    # 성장성비율(매출액증가율/영업이익증가율) 계산을 위해 가장 오래된 연도의 전년도도 조회
    prev_year = str(int(years[0]) - 1)
    query_years = [prev_year] + years
    print(f"  조회 대상: {', '.join(years)}년 (분기별) + {prev_year}년(증가율 비교용)")

    print("\n[2/3] DART API 조회")
    try:
        dart_data = build_dart_data(corp_code, query_years)
    except RuntimeError as e:
        print(f"\n[중단] {e}")
        print("  사용한도/인증/시스템 오류로 이 회사의 빌드를 중단합니다. (부분 데이터 생성 방지)")
        sys.exit(1)

    print(f"  재무상태표: {len(dart_data['BS'])}개 항목")
    print(f"  손익계산서: {len(dart_data['IS'])}개 항목")
    print(f"  포괄손익계산서: {len(dart_data['CIS'])}개 항목")

    if not any(dart_data[k] for k in ["BS", "IS", "CIS"]):
        print("조회된 재무데이터가 없습니다.")
        return

    print("\n[3/3] 엑셀 파일 생성")
    wb = Workbook()

    # 손익계산서
    is_financial = dart_data.get("bs_is_financial", False)
    if is_financial:
        # 금융업: 금융회사 표준양식
        ws_is = write_fin_is_template_sheet(wb, dart_data, company_name)
        if ws_is:
            print("  손익계산서: 금융회사 표준양식 적용 완료")
        else:
            ws_is = wb.create_sheet("손익계산서", 0)
            n = write_financial_sheet(ws_is, f"{company_name} - 손익계산서(포괄)", dart_data["CIS"], years)
            print(f"  손익계산서: {n}개 항목 (금융업 기본 형식)")
    else:
        # 일반기업: 일반회사 표준양식
        ws_is = write_is_template_sheet(wb, dart_data, company_name)
        if ws_is:
            print("  손익계산서: 표준양식 적용 완료")
        else:
            ws_is = wb.create_sheet("손익계산서", 0)
            n = write_financial_sheet(ws_is, f"{company_name} - 손익계산서", dart_data["IS"], years)
            print(f"  손익계산서: {n}개 항목 (기본 형식)")

    # 재무상태표 (동적 생성)
    bs_result = write_bs_template_sheet(wb, dart_data, company_name)
    if bs_result:
        ws_bs, bs_count = bs_result
        print(f"  재무상태표: {bs_count}개 항목")
    else:
        ws_bs = wb.create_sheet("재무상태표")
        n = write_financial_sheet(ws_bs, f"{company_name} - 재무상태표", dart_data["BS"], years)
        print(f"  재무상태표: {n}개 항목 (기본 형식)")

    # 재무비율
    ws_ratio = write_ratio_template_sheet(wb, dart_data, company_name)
    if ws_ratio:
        print("  재무비율: 표준양식 적용 완료")

    # EBITDA 검증 및 근거 (일반회사 손익계산서 양식일 때만 — 금융업 제외)
    if ws_is is not None and not is_financial:
        summary = write_ebitda_basis_sheet(wb, dart_data, company_name, ws_is)
        if summary:
            print(f"  EBITDA_근거: {summary['periods']}개 기간 "
                  f"(산식검증 {summary['formula_ok']}/{summary['periods']}, "
                  f"구성정합 {summary['recon_ok']}/{summary['recon_total']})")

    # 기본 빈 시트 제거
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    # 저장
    filename = f"{company_name}_재무데이터_{years[0]}_{years[-1]}.xlsx"
    for ch in ['/', '\\', ':', '*', '?', '"', '<', '>', '|']:
        filename = filename.replace(ch, '_')

    output_dir = os.path.join(SCRIPT_DIR, "재무데이터")
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, filename)
    wb.save(output_path)
    print(f"\n 완료: {output_path}")


if __name__ == "__main__":
    main()
