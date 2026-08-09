# -*- coding: utf-8 -*-
"""
EBITDA 검증 도구
- 재무데이터 엑셀의 EBITDA (영업이익 + 감가상각비) vs FnGuide EBITDA 비교
- FnGuide에서 영업이익 + 감가상각비 + 무형자산상각비를 가져와 교차 검증
_organized by CIB
"""
import sys
import os
import re
import urllib.request

if sys.platform == 'win32':
    sys.stdin.reconfigure(encoding='utf-8', errors='replace')
    sys.stdout.reconfigure(encoding='utf-8')

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
except ImportError:
    os.system(f"{sys.executable} -m pip install openpyxl")
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(SCRIPT_DIR, "재무데이터")
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "FNGUIDE검증")

# 재무데이터 엑셀 열 매핑
TEMPLATE_COLUMNS = [
    ("2025", "4Q"), ("2025", "3Q"), ("2025", "2Q"), ("2025", "1Q"),
    ("2024", "4Q"), ("2024", "3Q"), ("2024", "2Q"), ("2024", "1Q"),
    ("2023", "4Q"), ("2023", "3Q"), ("2023", "2Q"), ("2023", "1Q"),
    ("2022", "4Q"), ("2022", "3Q"), ("2022", "2Q"), ("2022", "1Q"),
]

# 연간(4Q) 기간만 (FnGuide는 연간 데이터)
ANNUAL_PERIODS = [("2025", "4Q"), ("2024", "4Q"), ("2023", "4Q"), ("2022", "4Q")]
ANNUAL_YEARS = ["2025", "2024", "2023", "2022"]


# ─── 엑셀 헤더 기반 컬럼 매핑 (정적 TEMPLATE_COLUMNS 대체) ───
# 재무데이터 파일은 분기 롤링으로 열이 이동하므로 위치 고정 매핑은 시점에 따라 어긋남.

def _header_columns(ws):
    """1행 헤더(C열부터)를 [(yr, q), ...]로 파싱. 인식 불가 열은 ("", "")로 자리 유지.
    '2026년 1분기'→('2026','1Q'), '2025년말'→('2025','4Q')."""
    cols = []
    for c in range(3, ws.max_column + 1):
        h = str(ws.cell(row=1, column=c).value or "").replace(" ", "").strip()
        m = re.match(r"^(\d{4})년말$", h)
        if m:
            cols.append((m.group(1), "4Q"))
            continue
        m = re.match(r"^(\d{4})년(\d)분기$", h)
        if m:
            cols.append((m.group(1), f"{m.group(2)}Q"))
            continue
        cols.append(("", ""))
    return cols


# ─── FnGuide 신버전(wcomp.fnguide.com) JSON API ───
# 2026-08 사이트 개편으로 구 comp.fnguide.com ASP 페이지 폐지 → JSON API 직접 호출.
# 값 단위: 억원(소수 2자리) → ×100 = 백만원으로 환산해 반환.
import json as _json
import urllib.parse as _uparse

FNG_API_HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/127.0 Safari/537.36"),
    "Referer": "https://wcomp.fnguide.com/CompanyInfo/Finance",
    "X-Requested-With": "XMLHttpRequest",
}


def _fnguide_api(endpoint, stock_code, freq_typ="Y", consol_typ="C"):
    """wcomp API 호출 → dataset dict 또는 None."""
    url = (f"https://wcomp.fnguide.com/CompanyInfo/{endpoint}?"
           + _uparse.urlencode({"cmp_cd": stock_code, "freq_typ": freq_typ,
                                "consol_typ": consol_typ}))
    try:
        req = urllib.request.Request(url, headers=FNG_API_HEADERS)
        with urllib.request.urlopen(req, timeout=20) as resp:
            payload = _json.loads(resp.read().decode("utf-8", errors="replace"))
        ds = payload.get("dataset") or {}
        if ds.get("header") and ds.get("data"):
            return ds
    except Exception as e:
        print(f"  [FnGuide API] {endpoint} 실패: {e}")
    return None


def _fng_columns(ds, quarterly=False):
    """header에서 (VAL인덱스, 'YYYY/MM') 목록. 전년동기/대비 열 제외.
    연간 조회에서는 '(최근분기)' 열도 제외."""
    cols = []
    for idx, h in enumerate(ds["header"]):
        label = (h.get("YYMM") or "").strip()
        if not label or "전년동기" in label or "대비" in label:
            continue
        base = label.split()[0]
        if not re.match(r"^\d{4}/\d{2}$", base):
            continue
        if not quarterly and "최근분기" in label:
            continue
        cols.append((idx, base))
    return cols


def _fng_row_map(ds, pred, quarterly=False):
    """pred(라벨) True인 모든 행을 합산 → {'YYYY/MM': 백만원} dict."""
    out = {}
    for row in ds["data"]:
        name = (row.get("NAME") or "").strip()
        if not pred(name):
            continue
        for idx, base in _fng_columns(ds, quarterly):
            raw = row.get(f"VAL{idx + 1}")
            if raw in (None, "", "-"):
                continue
            try:
                v = float(str(raw).replace(",", "")) * 100  # 억원 → 백만원
            except ValueError:
                continue
            out[base] = out.get(base, 0) + v
    return out


def _fng_dep_pred(n):
    """감가상각비 계열 (유형자산·투자부동산·사용권 포함, 대손 제외)."""
    return "감가상각비" in n and "대손" not in n


def _fng_amort_pred(n):
    """무형자산상각 계열 (개발비상각 포함)."""
    return "무형자산상각" in n or n == "개발비상각"


def fetch_fnguide_data(stock_code):
    """FnGuide 연간 데이터 (신버전 wcomp API). 반환 형태는 구버전 스크래퍼와 동일:
    {years: ['2023/12',...], 영업이익/매출액/감가상각비/무형자산상각비/BS항목: [백만원,...]}"""
    is_ds = _fnguide_api("getFinIncome", stock_code)
    if not is_ds:
        return None
    cols = _fng_columns(is_ds)
    if not cols:
        return None
    years = [b for _, b in cols]
    result = {"years": years}

    op_m = _fng_row_map(is_ds, lambda n: n == "영업이익")
    sales_m = _fng_row_map(is_ds, lambda n: n.startswith("매출액"))
    result["영업이익"] = [op_m.get(y) for y in years]
    result["매출액"] = [sales_m.get(y) for y in years]

    cf_ds = _fnguide_api("getFinCashFlow", stock_code)
    dep_m = _fng_row_map(cf_ds, _fng_dep_pred) if cf_ds else {}
    amort_m = _fng_row_map(cf_ds, _fng_amort_pred) if cf_ds else {}
    result["감가상각비"] = [dep_m.get(y) for y in years]
    result["무형자산상각비"] = [amort_m.get(y) for y in years]

    bs_ds = _fnguide_api("getFinBalance", stock_code)
    bs_keys = ["유동자산", "비유동자산", "유동부채", "비유동부채", "자본금",
               "현금및현금성자산", "단기차입금", "단기사채", "장기차입금", "사채"]
    for key in bs_keys:
        if bs_ds:
            m = _fng_row_map(bs_ds, lambda n, _k=key: n == _k)
            result[key] = [m.get(y) for y in years]
        else:
            result[key] = []
    return result


def fetch_fnguide_quarterly(stock_code):
    """FnGuide 분기(최근 4개 분기, 3개월 기준) 데이터.
    {quarters: ['2025/06',...,'2026/03'], 영업이익/매출액/감가상각비/무형자산상각비: [백만원,...]}"""
    is_ds = _fnguide_api("getFinIncome", stock_code, freq_typ="Q")
    if not is_ds:
        return None
    cols = _fng_columns(is_ds, quarterly=True)
    if not cols:
        return None
    quarters = [b for _, b in cols]
    op_m = _fng_row_map(is_ds, lambda n: n == "영업이익", quarterly=True)
    sales_m = _fng_row_map(is_ds, lambda n: n.startswith("매출액"), quarterly=True)
    cf_ds = _fnguide_api("getFinCashFlow", stock_code, freq_typ="Q")
    dep_m = _fng_row_map(cf_ds, _fng_dep_pred, quarterly=True) if cf_ds else {}
    amort_m = _fng_row_map(cf_ds, _fng_amort_pred, quarterly=True) if cf_ds else {}
    return {
        "quarters": quarters,
        "영업이익": [op_m.get(q) for q in quarters],
        "매출액": [sales_m.get(q) for q in quarters],
        "감가상각비": [dep_m.get(q) for q in quarters],
        "무형자산상각비": [amort_m.get(q) for q in quarters],
    }


# ─── FnGuide 구버전 스크래핑 (2026-08 사이트 개편으로 폐기 — 참고용 보존) ───

def _fetch_fnguide_data_legacy(stock_code):
    """
    FnGuide 재무제표 페이지에서 연간 데이터 추출.
    HTML <td title="..."> 속성에서 백만원 단위 정밀 값 사용.
    반환: {
        "years": ["2022/12", "2023/12", ...],
        "영업이익": [값1, 값2, ...],    # 백만원 (정밀)
        "감가상각비": [값1, 값2, ...],   # 백만원 (정밀, 유형+사용권+투자부동산)
        "무형자산상각비": [값1, 값2, ...], # 백만원 (정밀)
    }
    """
    url = (f"https://comp.fnguide.com/SVO2/ASP/SVD_Finance.asp?"
           f"pGB=1&gicode=A{stock_code}&cID=&MenuYn=Y&ReportGB=D&NewMenuID=104&stkGb=701")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            html = resp.read().decode("utf-8", errors="replace")
    except Exception as e:
        print(f"  [FnGuide] 접속 실패: {e}")
        return None

    result = {"years": [], "영업이익": [], "감가상각비": [], "무형자산상각비": []}

    def extract_div(div_id):
        """div 영역 HTML 추출"""
        match = re.search(rf'id="{div_id}"[^>]*>(.*?)(?=<div\s+id=|$)', html, re.DOTALL)
        return match.group(1) if match else ""

    def get_year_headers(div_html):
        """연도 헤더 추출"""
        ths = re.findall(r"<th[^>]*>([^<]+)</th>", div_html)
        return [t for t in ths if re.match(r"20\d{2}/\d{2}", t)][:4]

    def find_row_titles(div_html, keyword, exclude=None):
        """
        키워드 행을 찾고 td title 속성에서 값 추출 → 백만원 단위로 변환.
        title 값은 억원 단위 (소수점 2자리) → ×100 = 백만원
        음수는 (12,634) 형태이거나 -12,634 형태 모두 대응.
        """
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", div_html, re.DOTALL)
        for tr in rows:
            th_match = re.search(r"<th[^>]*>(.*?)</th>", tr, re.DOTALL)
            if not th_match:
                continue
            th_text = re.sub(r"<[^>]+>", "", th_match.group(1)).replace("&nbsp;", " ").strip()
            if keyword not in th_text:
                continue
            if exclude and any(ex in th_text for ex in exclude):
                continue
            tds = re.findall(r"<td([^>]*)>(.*?)</td>", tr, re.DOTALL)
            vals = []
            for attrs, inner in tds:
                title_m = re.search(r'title="([^"]+)"', attrs)
                if title_m:
                    raw = title_m.group(1)
                else:
                    raw = re.sub(r"<[^>]+>", "", inner)
                raw = raw.replace(",", "").replace(" ", "").replace("&nbsp;", "").strip()
                # 괄호 음수 처리: (12,634) → -12634
                if raw.startswith("(") and raw.endswith(")"):
                    raw = "-" + raw[1:-1]
                if re.match(r"^-?[\d.]+$", raw) and raw not in ("-", "."):
                    val_억 = float(raw)
                    # 억원 → 백만원 (× 100)
                    vals.append(val_억 * 100)
                elif raw in ("", "-"):
                    vals.append(None)
                if len(vals) >= 4:
                    break
            return vals
        return []

    # 손익계산서 (연간)
    is_div = extract_div("divSonikY")
    if is_div:
        result["years"] = get_year_headers(is_div)
        result["영업이익"] = find_row_titles(is_div, "영업이익", exclude=["증가", "률"])
        result["매출액"] = find_row_titles(is_div, "매출액", exclude=["증가", "원가율", "원가"])

    # 현금흐름표 (연간) — title 속성 = 백만원 단위
    cf_div = extract_div("divCashY")
    if cf_div:
        result["감가상각비"] = find_row_titles(cf_div, "감가상각비")
        result["무형자산상각비"] = find_row_titles(cf_div, "무형자산상각비")

    # 재무상태표 (연간) — 두 번째 매칭이 연결 기준
    bs_div = extract_div("divDaechaY")
    if bs_div:
        # BS 항목들 — 라벨이 두 번 등장 (별도/연결). 두 번째 매칭 우선.
        for kw, kw_label in [
            ("유동자산계산에 참여한 계정", "유동자산"),
            ("비유동자산계산에 참여한 계정", "비유동자산"),
            ("유동부채계산에 참여한 계정", "유동부채"),
            ("비유동부채계산에 참여한 계정", "비유동부채"),
            ("자본금", "자본금"),
            ("현금및현금성자산", "현금및현금성자산"),
            ("단기차입금", "단기차입금"),
            ("단기사채", "단기사채"),
            ("장기차입금", "장기차입금"),
        ]:
            vals = _find_all_rows_titles(bs_div, kw)
            # 연결 기준 = 두 번째 매칭 (없으면 첫 번째)
            if len(vals) >= 2:
                result[kw_label] = vals[1]
            elif len(vals) == 1:
                result[kw_label] = vals[0]
            else:
                result[kw_label] = []
        # 사채는 단독 키워드라 다른 라벨에 잘못 매칭 위험 → 정확 매칭 함수 사용
        bond_vals = _find_all_rows_titles(bs_div, "사채", exact=True)
        if len(bond_vals) >= 2:
            result["사채"] = bond_vals[1]
        elif len(bond_vals) == 1:
            result["사채"] = bond_vals[0]
        else:
            result["사채"] = []

    return result


def _find_all_rows_titles(div_html, keyword, exact=False, mode="startswith"):
    """키워드 매칭 모든 행의 title 값 추출 (List of List).
    exact=True면 라벨이 정확히 keyword인 경우만.
    mode='startswith': 라벨이 keyword로 시작해야 매칭 (substring 충돌 회피, 기본).
    mode='contains': substring 매칭 (기존 동작)."""
    rows = re.findall(r"<tr[^>]*>(.*?)</tr>", div_html, re.DOTALL)
    results = []
    for tr in rows:
        th_match = re.search(r"<th[^>]*>(.*?)</th>", tr, re.DOTALL)
        if not th_match:
            continue
        th_text = re.sub(r"<[^>]+>", "", th_match.group(1)).replace("&nbsp;", " ").strip()
        if exact:
            if th_text != keyword:
                continue
        elif mode == "startswith":
            if not th_text.startswith(keyword):
                continue
        else:
            if keyword not in th_text:
                continue
        # title 속성 추출 (억원)
        tds = re.findall(r"<td([^>]*)>(.*?)</td>", tr, re.DOTALL)
        vals = []
        for attrs, inner in tds:
            title_m = re.search(r'title="([^"]+)"', attrs)
            if title_m:
                raw = title_m.group(1)
            else:
                raw = re.sub(r"<[^>]+>", "", inner)
            raw = raw.replace(",", "").replace(" ", "").replace("&nbsp;", "").strip()
            if raw.startswith("(") and raw.endswith(")"):
                raw = "-" + raw[1:-1]
            if re.match(r"^-?[\d.]+$", raw) and raw not in ("-", "."):
                # 억원 → 백만원 (× 100)
                vals.append(float(raw) * 100)
            elif raw in ("", "-"):
                vals.append(None)
            if len(vals) >= 4:
                break
        results.append(vals)
    return results


# ─── 재무데이터 엑셀 읽기 ───

IS_ITEMS = ["매출액", "매출원가", "매출원가율", "매출총이익", "판매비와관리비",
            "판관비율", "영업이익", "영업외수익", "영업외비용", "(법인세비용차감전)",
            "법인세비용", "계속사업이익", "당기순이익", "감가상각비", "EBITDA"]


def _get_strict_label(rows, keyword, exact=False):
    """소계/합계 행 스킵하며 키워드와 일치하는 첫 매칭 행의 {year: 값} 반환.
    기본은 정확 매칭 (exact=True), 그 외에는 startswith로 substring 충돌 회피."""
    kw_clean = keyword.replace(" ", "")
    for label, values in rows:
        raw = str(label).strip()
        if raw.startswith("(") or "합계" in raw:
            continue
        clean = raw.replace("ㆍ", "").replace("[", "").replace("]", "").replace(" ", "").strip()
        if exact:
            if clean == kw_clean:
                return values
        else:
            # startswith로 substring 충돌 회피 ("유동자산" 키워드가 "비유동자산"에 매칭 안 됨)
            if clean.startswith(kw_clean):
                return values
    return {}


def read_full_excel_data(filepath):
    """재무데이터 엑셀에서 검증에 필요한 BS/IS/비율 핵심 항목 모두 추출.
    return: {
      "is_rows": [...], "영업이익": {yr:val}, "감가상각비": ..., "EBITDA": ...,
      "매출액": ..., "유동자산": ..., "비유동자산": ..., "유동부채": ..., "비유동부채": ...,
      "자산총계": ..., "부채총계": ..., "자본총계": ..., "자본금": ...,
      "현금및현금성자산": ..., "단기차입금및유동성장기부채": ...,
      "총차입금": ..., (차입금의존도 × 자산총계 / 100)
      "부채비율_ratio": ..., "유동비율_ratio": ..., "이자보상배율_ratio": ...,
      "자기자본비율_ratio": ..., "차입금의존도_ratio": ...,
    }
    """
    wb = load_workbook(filepath, data_only=True)
    result = {"is_rows": [], "영업이익": {}, "감가상각비": {}, "EBITDA": {}}

    # 손익계산서 (연간 4Q)
    if "손익계산서" in wb.sheetnames:
        ws_is = wb["손익계산서"]
        _cols_is = _header_columns(ws_is)
        is_rows = []
        for r in range(2, ws_is.max_row + 1):
            label = ws_is.cell(row=r, column=2).value
            if not label: continue
            values = {}
            for col_idx, col_key in enumerate(_cols_is):
                yr, q = col_key
                if q == "4Q":
                    val = ws_is.cell(row=r, column=col_idx + 3).value
                    if val is not None:
                        values[yr] = val
            if values:
                is_rows.append((label, values))
            clean = label.replace("ㆍ", "").replace(" ", "").strip()
            for key in ("영업이익", "감가상각비", "EBITDA", "매출액"):
                if clean == key:
                    for yr, val in values.items():
                        if isinstance(val, (int, float)):
                            result.setdefault(key, {})[yr] = val
        result["is_rows"] = is_rows

    # 재무상태표 (연간 4Q)
    bs_rows = []
    if "재무상태표" in wb.sheetnames:
        ws_bs = wb["재무상태표"]
        _cols_bs = _header_columns(ws_bs)
        for r in range(2, ws_bs.max_row + 1):
            label = ws_bs.cell(row=r, column=2).value
            if not label: continue
            values = {}
            for col_idx, col_key in enumerate(_cols_bs):
                yr, q = col_key
                if q == "4Q":
                    val = ws_bs.cell(row=r, column=col_idx + 3).value
                    if val is not None:
                        values[yr] = val
            if values:
                bs_rows.append((label, values))

    # BS 핵심 항목 (소계 행 제외 strict)
    for kw, key in [("유동자산","유동자산"), ("비유동자산","비유동자산"),
                     ("유동부채","유동부채"), ("비유동부채","비유동부채"),
                     ("자산총계","자산총계"), ("부채총계","부채총계"),
                     ("자본총계","자본총계"), ("자본금","자본금"),
                     ("현금및현금성자산","현금및현금성자산"),
                     ("단기금융상품","단기금융상품")]:
        result[key] = _get_strict_label(bs_rows, kw)

    # 단기차입금및유동성장기부채 통합 라벨 우선
    st_combined = _get_strict_label(bs_rows, "단기차입금및유동성장기부채")
    if not st_combined:
        st_combined = _get_strict_label(bs_rows, "단기차입금및사채")
    result["단기차입금및유동성장기부채"] = st_combined

    # 재무비율 (연간 4Q)
    if "재무비율" in wb.sheetnames:
        ws_r = wb["재무비율"]
        _cols_r = _header_columns(ws_r)
        ratio_rows = []
        for r in range(2, ws_r.max_row + 1):
            label = ws_r.cell(row=r, column=2).value
            if not label: continue
            values = {}
            for col_idx, col_key in enumerate(_cols_r):
                yr, q = col_key
                if q == "4Q":
                    val = ws_r.cell(row=r, column=col_idx + 3).value
                    if val is not None:
                        values[yr] = val
            if values:
                ratio_rows.append((label, values))
        for kw, key in [("부채비율","부채비율_ratio"), ("유동비율","유동비율_ratio"),
                         ("이자보상배율","이자보상배율_ratio"),
                         ("자기자본비율","자기자본비율_ratio"),
                         ("차입금의존도","차입금의존도_ratio")]:
            result[key] = _get_strict_label(ratio_rows, kw)

    # 총차입금 = 차입금의존도 × 자산총계
    total_debt = {}
    dep = result.get("차입금의존도_ratio", {})
    assets = result.get("자산총계", {})
    for yr in dep:
        if yr in assets and isinstance(dep[yr], (int, float)) and isinstance(assets[yr], (int, float)):
            total_debt[yr] = dep[yr] / 100.0 * assets[yr]
    result["총차입금"] = total_debt

    wb.close()
    return result


def read_excel_data(filepath):
    """
    재무데이터 엑셀에서 연간(4Q) 손익계산서 전체 + 재무비율 핵심 읽기.
    반환: {
        "is_rows": [(label, {year: 값}), ...],  # 손익계산서 전체 행 (순서 유지)
        "영업이익": {year: 값},
        "감가상각비": {year: 값},
        "EBITDA": {year: 값},
    }
    """
    wb = load_workbook(filepath, data_only=True)
    ws = wb["손익계산서"]
    _cols = _header_columns(ws)

    is_rows = []
    key_data = {"영업이익": {}, "감가상각비": {}, "EBITDA": {}}

    for r in range(2, ws.max_row + 1):
        label = ws.cell(row=r, column=2).value
        if not label:
            continue
        clean = label.replace("ㆍ", "").replace(" ", "").strip()

        # IS 행 전체 읽기
        values = {}
        for col_idx, col_key in enumerate(_cols):
            yr, q = col_key
            if q == "4Q":
                val = ws.cell(row=r, column=col_idx + 3).value
                if val is not None:
                    values[yr] = val
        if values:
            is_rows.append((label, values))

        # 핵심 항목 별도 저장
        for key in key_data:
            if clean == key:
                for yr, val in values.items():
                    if isinstance(val, (int, float)):
                        key_data[key][yr] = val

    wb.close()
    return {"is_rows": is_rows, **key_data}


# 비상장/표기차이 회사의 FnGuide 종목코드 수동 매핑
# corpcode_cache에 stock_code가 없거나 정확한 매칭이 안 되는 경우 우선 사용
MANUAL_FNGUIDE_CODE = {
    "SK에코플랜트": "003340",
    "에스케이에코플랜트": "003340",
    "삼성물산": "028260",  # 옛 삼성물산(000830) 대신 현재 삼성물산
    # None = FnGuide 미커버(비상장) 명시 — 부분 매칭이 엉뚱한 상장사를 잡는 것 방지
    "포스코이앤씨": None,
    "롯데건설": None,
    "현대엔지니어링": None,
}


def find_stock_code_candidates(company_name):
    """corpcode_cache.xml에서 종목코드 후보 리스트 반환 (우선순위 순)"""
    import xml.etree.ElementTree as ET
    cache_path = os.path.join(SCRIPT_DIR, "corpcode_cache.xml")
    if not os.path.exists(cache_path):
        print("corpcode_cache.xml 없음. 재무데이터_엑셀변환.py를 먼저 실행하세요.")
        return []
    tree = ET.parse(cache_path)
    candidates = []
    seen = set()

    def add(stock):
        if stock and stock not in seen:
            candidates.append(stock)
            seen.add(stock)

    # 0) 수동 매핑 우선 적용 (None = 미커버 명시 → 후보 없음)
    if company_name in MANUAL_FNGUIDE_CODE:
        _mc = MANUAL_FNGUIDE_CODE[company_name]
        if _mc is None:
            return []
        add(_mc)

    # 1) 정확한 이름 매칭
    for item in tree.getroot().findall("list"):
        name = item.findtext("corp_name", "")
        stock = item.findtext("stock_code", "").strip()
        if name == company_name and stock:
            add(stock)
    # 2) 부분 매칭 (회사명이 corpcode에 포함)
    for item in tree.getroot().findall("list"):
        name = item.findtext("corp_name", "")
        stock = item.findtext("stock_code", "").strip()
        if company_name in name and stock:
            add(stock)
    # 3) 역방향 부분 매칭
    for item in tree.getroot().findall("list"):
        name = item.findtext("corp_name", "")
        stock = item.findtext("stock_code", "").strip()
        if name and stock and name in company_name:
            add(stock)
    # 4) 핵심 부분 문자열 매칭
    clean_input = company_name.replace(" ", "")
    name_match_scores = []
    for item in tree.getroot().findall("list"):
        name = item.findtext("corp_name", "").replace(" ", "")
        stock = item.findtext("stock_code", "").strip()
        if not stock or len(name) < 3 or stock in seen:
            continue
        short, long = (name, clean_input) if len(name) <= len(clean_input) else (clean_input, name)
        for size in range(len(short), 2, -1):
            substr = short[:size]
            if substr in long and size >= 3:
                name_match_scores.append((size, stock))
                break
    name_match_scores.sort(reverse=True)
    for _, stock in name_match_scores:
        add(stock)

    return candidates


def find_stock_code(company_name):
    """단일 종목코드 반환 (하위 호환)"""
    candidates = find_stock_code_candidates(company_name)
    return candidates[0] if candidates else None


# ─── 메인 ───

def main():
    print("=" * 55)
    print("  EBITDA 검증 도구 (재무데이터 vs FnGuide)")
    print("  _organized by CIB")
    print("=" * 55)

    # 회사 선택
    if len(sys.argv) > 1:
        company_name = " ".join(sys.argv[1:]).strip()
    else:
        company_name = input("\n회사명을 입력하세요: ").strip()

    if not company_name:
        print("회사명을 입력해주세요.")
        return

    # 재무데이터 파일 찾기
    files = [f for f in os.listdir(INPUT_DIR) if company_name in f and f.endswith(".xlsx") and not f.startswith("~$")]
    if not files:
        print(f"'{company_name}' 재무데이터 파일이 없습니다. 먼저 재무데이터_엑셀변환.py를 실행하세요.")
        return
    filepath = os.path.join(INPUT_DIR, files[0])
    print(f"\n[1/3] 재무데이터: {files[0]}")

    # 종목코드 후보
    candidates = find_stock_code_candidates(company_name)
    if not candidates:
        print(f"  '{company_name}' 종목코드를 찾을 수 없습니다.")
        return

    # 재무데이터 읽기
    print(f"\n[2/3] 재무데이터 읽기")
    excel_data = read_excel_data(filepath)
    print(f"  손익계산서: {len(excel_data['is_rows'])}개 항목")
    for key in ["영업이익", "감가상각비", "EBITDA"]:
        years_found = list(excel_data[key].keys())
        print(f"  {key}: {years_found}")

    # FnGuide 데이터: 후보 종목코드 순회하며 최근(2024/2025) 데이터 있는 것 선택
    print(f"\n[3/3] FnGuide 데이터 조회 (후보 {len(candidates)}개)")
    fn_data = None
    stock_code = None
    for cand in candidates:
        data = fetch_fnguide_data(cand)
        if data and data.get("years"):
            recent_years = [y.split("/")[0] for y in data["years"]]
            if any(yr in ("2024", "2025") for yr in recent_years):
                fn_data = data
                stock_code = cand
                print(f"  종목코드: {cand} (기간: {data['years']})")
                break
            else:
                print(f"  종목코드 {cand}: 구 데이터({recent_years[:2]}) → 다음 후보")
    if not fn_data:
        # 아무 후보도 최근 데이터 없음 → 첫 후보의 데이터라도 사용
        stock_code = candidates[0]
        fn_data = fetch_fnguide_data(stock_code)
        if fn_data and fn_data.get("years"):
            print(f"  종목코드: {stock_code} (최근 데이터 없음)")
    if not fn_data or not fn_data["years"]:
        print("  FnGuide 데이터 조회 실패")
        return
    print(f"  FnGuide 기간: {fn_data['years']}")

    # ── 비교표 출력 ──
    print("\n" + "=" * 75)
    print(f"  {company_name} EBITDA 검증 결과")
    print("=" * 75)

    # FnGuide 연도 → 우리 연도 매핑
    fn_year_map = {}
    for fn_yr in fn_data["years"]:
        yr = fn_yr.split("/")[0]
        fn_year_map[yr] = fn_data["years"].index(fn_yr)

    header = f"{'항목':20s}"
    for yr in ANNUAL_YEARS:
        header += f"  {yr + '년':>10s}"
    print(header)
    print("-" * 75)

    def row_str(label, our_vals, fn_vals=None):
        """비교 행 출력 (백만원)"""
        line = f"{label:20s}"
        for yr in ANNUAL_YEARS:
            our_v = our_vals.get(yr)
            if our_v is not None:
                # 원 → 백만원
                line += f"  {our_v / 1e6:>12,.0f}"
            else:
                line += f"  {'':>12s}"
        if fn_vals is not None:
            line += "  (FnGuide)"
        return line

    def fn_row_str(label, fn_key):
        """FnGuide 행 출력 (백만원)"""
        line = f"{label:20s}"
        vals = fn_data.get(fn_key, [])
        for yr in ANNUAL_YEARS:
            idx = fn_year_map.get(yr)
            if idx is not None and idx < len(vals) and vals[idx] is not None:
                line += f"  {vals[idx]:>12,.0f}"
            else:
                line += f"  {'':>12s}"
        return line

    # 우리 데이터 (원 → 백만원)
    print(row_str("① 영업이익(자체)", excel_data["영업이익"]))
    print(fn_row_str("  FnGuide 영업이익", "영업이익"))
    print()
    print(row_str("② 감가상각비(자체)", excel_data["감가상각비"]))
    print(fn_row_str("  FnGuide 감가상각비", "감가상각비"))
    print(fn_row_str("  FnGuide 무형자산상각비", "무형자산상각비"))
    print()

    # EBITDA 비교
    print(row_str("③ EBITDA(자체=①+②)", excel_data["EBITDA"]))

    # FnGuide EBITDA = 영업이익 + 감가상각비 + 무형자산상각비 (백만원)
    fn_ebitda_line = f"{'  FnGuide EBITDA':20s}"
    fn_ebitda_vals = {}
    for yr in ANNUAL_YEARS:
        idx = fn_year_map.get(yr)
        if idx is not None:
            op = fn_data["영업이익"][idx] if idx < len(fn_data["영업이익"]) else None
            dep = fn_data["감가상각비"][idx] if idx < len(fn_data["감가상각비"]) else None
            amort = fn_data["무형자산상각비"][idx] if idx < len(fn_data["무형자산상각비"]) else None
            if op is not None and dep is not None:
                fn_ebitda = op + dep + (amort or 0)
                fn_ebitda_vals[yr] = fn_ebitda
                fn_ebitda_line += f"  {fn_ebitda:>12,.0f}"
            else:
                fn_ebitda_line += f"  {'':>12s}"
        else:
            fn_ebitda_line += f"  {'':>12s}"
    print(fn_ebitda_line)
    print()

    # 차이 (백만원)
    diff_line = f"{'④ 차이(③-FnGuide)':20s}"
    any_diff = False
    for yr in ANNUAL_YEARS:
        our_ebitda = excel_data["EBITDA"].get(yr)
        fn_ebitda = fn_ebitda_vals.get(yr)
        if our_ebitda is not None and fn_ebitda is not None:
            diff = our_ebitda / 1e6 - fn_ebitda
            diff_line += f"  {diff:>+12,.0f}"
            # 백만원 단위 ±5 이내 일치로 간주 (반올림 오차)
            if abs(diff) > 5:
                any_diff = True
        else:
            diff_line += f"  {'':>12s}"
    print(diff_line)
    print("-" * 75)

    # 단위 안내
    print("(단위: 백만원)")
    if any_diff:
        print("\n⚠ 차이 발생: FnGuide 감가상각비 분류 차이 가능")
    else:
        print("\n✓ EBITDA 일치 (백만원 단위 정밀)")

    # ── 엑셀 저장 (시트1: EBITDA 검증, 시트2: 재무지표 검증) ──
    full_excel = read_full_excel_data(filepath)
    metrics_result = compare_financial_metrics(full_excel, fn_data, fn_year_map)
    save_excel(company_name, excel_data, fn_data, fn_year_map, fn_ebitda_vals, any_diff,
               metrics_result=metrics_result, full_excel=full_excel)

    # ── 분기 검증 (신 API: 최근 4개 분기, 3개월 기준) ──
    try:
        verify_quarterly(company_name, filepath, stock_code)
    except Exception as e:
        print(f"  [분기 검증 생략] {e}")


def _read_excel_quarterly(filepath):
    """손익계산서 시트에서 분기(3개월 기준) 영업이익/감가상각비/EBITDA 추출.
    1~3Q 열은 3개월 값 그대로, 4Q(연간) 열은 연간 − (1Q+2Q+3Q)로 3개월 유도.
    반환: {"영업이익": {(yr,"1Q"): 값(원), ...}, "감가상각비": ..., "EBITDA": ...}"""
    wb = load_workbook(filepath, data_only=True)
    ws = wb["손익계산서"]
    cols = _header_columns(ws)
    raw = {"영업이익": {}, "감가상각비": {}, "EBITDA": {}}
    for r in range(2, ws.max_row + 1):
        label = ws.cell(row=r, column=2).value
        if not label:
            continue
        clean = str(label).replace("ㆍ", "").replace(" ", "").strip()
        if clean not in raw:
            continue
        for col_idx, (yr, q) in enumerate(cols):
            if not yr:
                continue
            val = ws.cell(row=r, column=col_idx + 3).value
            if isinstance(val, (int, float)):
                raw[clean][(yr, q)] = val
    wb.close()
    # 4Q 3개월 유도: 연간 − (1Q+2Q+3Q). 세 분기 모두 있어야 유도 (부분합 금지).
    out = {}
    for key, d in raw.items():
        od = dict(d)
        years = {yr for yr, q in d}
        for yr in years:
            annual = d.get((yr, "4Q"))
            q123 = [d.get((yr, f"{i}Q")) for i in (1, 2, 3)]
            if annual is not None and all(v is not None for v in q123):
                od[(yr, "4Q3M")] = annual - sum(q123)
            else:
                od.pop((yr, "4Q3M"), None)
        out[key] = od
    return out


def verify_quarterly(company_name, filepath, stock_code, quiet=False):
    """FnGuide 분기(3개월) 데이터와 자체 분기 EBITDA 교차 검증.
    비교 결과 리스트 반환 + FNGUIDE검증 엑셀에 '분기 검증' 시트 추가.
    반환: [{"quarter": "2026/03", "status": "OK|WARN|FAIL|N/A", ...}, ...] 또는 None"""
    fnq = fetch_fnguide_quarterly(stock_code)
    if not fnq or not fnq.get("quarters"):
        if not quiet:
            print("  [분기 검증] FnGuide 분기 데이터 없음")
        return None
    ours = _read_excel_quarterly(filepath)
    MONTH_Q = {"03": "1Q", "06": "2Q", "09": "3Q", "12": "4Q3M"}

    rows = []
    for i, fq in enumerate(fnq["quarters"]):
        yr, mm = fq.split("/")
        qkey = (yr, MONTH_Q.get(mm, ""))
        fn_op = fnq["영업이익"][i]
        fn_dep = (fnq["감가상각비"][i] or 0) + (fnq["무형자산상각비"][i] or 0) \
            if (fnq["감가상각비"][i] is not None or fnq["무형자산상각비"][i] is not None) else None
        fn_ebitda = (fn_op + fn_dep) if (fn_op is not None and fn_dep is not None) else None
        our_op = ours["영업이익"].get(qkey)
        our_dep = ours["감가상각비"].get(qkey)
        our_ebitda = ours["EBITDA"].get(qkey)
        # 원 → 백만원
        o_op = our_op / 1e6 if our_op is not None else None
        o_dep = our_dep / 1e6 if our_dep is not None else None
        o_eb = our_ebitda / 1e6 if our_ebitda is not None else None
        if o_eb is not None and fn_ebitda:
            diff_pct = (o_eb - fn_ebitda) / abs(fn_ebitda) * 100
            status = "OK" if abs(diff_pct) <= 2 else ("WARN" if abs(diff_pct) <= 5 else "FAIL")
        else:
            diff_pct, status = None, "N/A"
        rows.append({"quarter": fq, "our_op": o_op, "fn_op": fn_op,
                     "our_dep": o_dep, "fn_dep": fn_dep,
                     "our_ebitda": o_eb, "fn_ebitda": fn_ebitda,
                     "diff_pct": diff_pct, "status": status})

    if not quiet:
        print("\n" + "-" * 75)
        print("  분기 검증 (3개월 기준, 단위: 백만원)")
        print("-" * 75)
        print(f"{'분기':>8s} {'자체EBITDA':>12s} {'FnGuide':>12s} {'차이%':>8s}  {'판정':4s}"
              f"  (영업이익 자체/FN, 상각 자체/FN)")
        for r in rows:
            f = lambda v: f"{v:,.0f}" if v is not None else "-"
            print(f"{r['quarter']:>8s} {f(r['our_ebitda']):>12s} {f(r['fn_ebitda']):>12s} "
                  f"{(f'{r['diff_pct']:+.1f}' if r['diff_pct'] is not None else '-'):>8s}  {r['status']:4s}"
                  f"  ({f(r['our_op'])}/{f(r['fn_op'])}, {f(r['our_dep'])}/{f(r['fn_dep'])})")
        n_ok = sum(1 for r in rows if r["status"] == "OK")
        n_bad = sum(1 for r in rows if r["status"] == "FAIL")
        print(f"  → 분기 {len(rows)}개 중 OK {n_ok} / FAIL {n_bad}")

    # 검증 엑셀에 '분기 검증' 시트 추가
    out_path = os.path.join(OUTPUT_DIR, f"{company_name}_EBITDA검증.xlsx")
    if os.path.exists(out_path):
        try:
            wb = load_workbook(out_path)
            if "분기 검증" in wb.sheetnames:
                del wb["분기 검증"]
            ws = wb.create_sheet("분기 검증")
            ws.append([f"{company_name} 분기 EBITDA 검증 (3개월 기준, 단위: 백만원)"])
            ws.append(["※ 4Q는 연간-3개분기 차감 유도. FnGuide 상각 = 감가상각비(유형·사용권)+무형자산상각비"])
            ws.append([])
            ws.append(["분기", "자체 영업이익", "FN 영업이익", "자체 상각계", "FN 상각계",
                       "자체 EBITDA", "FN EBITDA", "차이(%)", "판정"])
            for r in rows:
                ws.append([r["quarter"], r["our_op"], r["fn_op"], r["our_dep"], r["fn_dep"],
                           r["our_ebitda"], r["fn_ebitda"],
                           round(r["diff_pct"], 2) if r["diff_pct"] is not None else None,
                           r["status"]])
            wb.save(out_path)
            if not quiet:
                print(f"  → '분기 검증' 시트 추가: {os.path.basename(out_path)}")
        except PermissionError:
            if not quiet:
                print("  [분기 검증] 엑셀 파일이 열려 있어 시트 추가 생략")
    return rows


def _fn_to_year_dict(fn_data, fn_year_map, fn_key):
    """FnGuide list → {year: 백만원} dict."""
    vals = fn_data.get(fn_key, []) if fn_data else []
    out = {}
    for yr in ANNUAL_YEARS:
        idx = fn_year_map.get(yr)
        if idx is not None and idx < len(vals) and vals[idx] is not None:
            out[yr] = vals[idx]
    return out


def compare_financial_metrics(our_data, fn_data, fn_year_map):
    """우리 자체 산출 vs FnGuide 비교.
    - 자체값은 원 단위 → 백만원 변환
    - FnGuide는 이미 백만원 단위
    return: list of dicts [{label, our:{yr:val}, fn:{yr:val}, diff_pct:{yr:pct}, status:{yr:str}}]
    """
    def to_백만(d):
        return {yr: v / 1_000_000 for yr, v in d.items() if isinstance(v, (int, float))}

    # FnGuide 합산 항목 (백만원)
    fn_유동자산 = _fn_to_year_dict(fn_data, fn_year_map, "유동자산")
    fn_비유동자산 = _fn_to_year_dict(fn_data, fn_year_map, "비유동자산")
    fn_유동부채 = _fn_to_year_dict(fn_data, fn_year_map, "유동부채")
    fn_비유동부채 = _fn_to_year_dict(fn_data, fn_year_map, "비유동부채")
    fn_자본금 = _fn_to_year_dict(fn_data, fn_year_map, "자본금")
    fn_현금 = _fn_to_year_dict(fn_data, fn_year_map, "현금및현금성자산")
    fn_단기차입금 = _fn_to_year_dict(fn_data, fn_year_map, "단기차입금")
    fn_단기사채 = _fn_to_year_dict(fn_data, fn_year_map, "단기사채")
    fn_장기차입금 = _fn_to_year_dict(fn_data, fn_year_map, "장기차입금")
    fn_사채 = _fn_to_year_dict(fn_data, fn_year_map, "사채")
    fn_매출액 = _fn_to_year_dict(fn_data, fn_year_map, "매출액")
    fn_영업이익 = _fn_to_year_dict(fn_data, fn_year_map, "영업이익")

    # FnGuide 계산 합계
    def _sum_dicts(*dicts):
        out = {}
        for yr in ANNUAL_YEARS:
            vals = [d.get(yr) for d in dicts if isinstance(d.get(yr), (int, float))]
            if vals:
                out[yr] = sum(vals)
        return out

    fn_자산총계 = _sum_dicts(fn_유동자산, fn_비유동자산)
    fn_부채총계 = _sum_dicts(fn_유동부채, fn_비유동부채)
    fn_자본총계 = {yr: fn_자산총계[yr] - fn_부채총계[yr]
                  for yr in fn_자산총계 if yr in fn_부채총계}
    fn_총차입금 = _sum_dicts(fn_단기차입금, fn_단기사채, fn_장기차입금, fn_사채)

    # FnGuide 계산 비율
    def _ratio(num, den, mul=100):
        out = {}
        for yr in ANNUAL_YEARS:
            if yr in num and yr in den and den[yr]:
                out[yr] = num[yr] / den[yr] * mul
        return out

    fn_부채비율 = _ratio(fn_부채총계, fn_자본총계)
    fn_유동비율 = _ratio(fn_유동자산, fn_유동부채)
    fn_자기자본비율 = _ratio(fn_자본총계, fn_자산총계)
    fn_차입금의존도 = _ratio(fn_총차입금, fn_자산총계)

    # 비교 항목 정의 (우리 → FnGuide)
    items = [
        ("매출액", to_백만(our_data.get("매출액", {})), fn_매출액, "백만원"),
        ("영업이익", to_백만(our_data.get("영업이익", {})), fn_영업이익, "백만원"),
        ("유동자산", to_백만(our_data.get("유동자산", {})), fn_유동자산, "백만원"),
        ("비유동자산", to_백만(our_data.get("비유동자산", {})), fn_비유동자산, "백만원"),
        ("자산총계", to_백만(our_data.get("자산총계", {})), fn_자산총계, "백만원"),
        ("유동부채", to_백만(our_data.get("유동부채", {})), fn_유동부채, "백만원"),
        ("비유동부채", to_백만(our_data.get("비유동부채", {})), fn_비유동부채, "백만원"),
        ("부채총계", to_백만(our_data.get("부채총계", {})), fn_부채총계, "백만원"),
        ("자본총계", to_백만(our_data.get("자본총계", {})), fn_자본총계, "백만원"),
        ("자본금", to_백만(our_data.get("자본금", {})), fn_자본금, "백만원"),
        ("현금및현금성자산", to_백만(our_data.get("현금및현금성자산", {})), fn_현금, "백만원"),
        ("총차입금(역산)", to_백만(our_data.get("총차입금", {})), fn_총차입금, "백만원"),
        ("부채비율", our_data.get("부채비율_ratio", {}), fn_부채비율, "%"),
        ("유동비율", our_data.get("유동비율_ratio", {}), fn_유동비율, "%"),
        ("자기자본비율", our_data.get("자기자본비율_ratio", {}), fn_자기자본비율, "%"),
        ("차입금의존도", our_data.get("차입금의존도_ratio", {}), fn_차입금의존도, "%"),
    ]

    result = []
    for label, our_v, fn_v, unit in items:
        diff_pct = {}
        status = {}
        for yr in ANNUAL_YEARS:
            o = our_v.get(yr)
            f = fn_v.get(yr)
            if isinstance(o, (int, float)) and isinstance(f, (int, float)) and f != 0:
                pct = (o - f) / abs(f) * 100
                diff_pct[yr] = pct
                if abs(pct) <= 5:
                    status[yr] = "OK"
                elif abs(pct) <= 15:
                    status[yr] = "WARN"
                else:
                    status[yr] = "FAIL"
            elif isinstance(o, (int, float)) and isinstance(f, (int, float)):
                diff_pct[yr] = 0
                status[yr] = "OK"
            else:
                diff_pct[yr] = None
                status[yr] = "n/a"
        result.append({
            "label": label,
            "our": our_v,
            "fn": fn_v,
            "diff_pct": diff_pct,
            "status": status,
            "unit": unit,
        })
    return result


def save_excel(company_name, excel_data, fn_data, fn_year_map, fn_ebitda_vals, any_diff,
                metrics_result=None, full_excel=None):
    """검증 결과를 엑셀로 저장 — 손익계산서 전체 + EBITDA 검증"""
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "EBITDA 검증"

    THIN = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )
    HEADER_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    SECTION_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    FN_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    DIFF_OK = Font(color="008000", bold=True)
    DIFF_WARN = Font(color="FF0000", bold=True)

    year_cols = ANNUAL_YEARS  # ["2025", "2024", "2023", "2022"]

    ws.column_dimensions["A"].width = 28
    for c in range(2, 6):
        ws.column_dimensions[chr(64 + c)].width = 15

    def apply_header(r):
        headers = ["구 분"] + [f"{yr}년" for yr in year_cols]
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=r, column=c, value=h)
            cell.font = Font(bold=True, size=10)
            cell.fill = HEADER_FILL
            cell.border = THIN
            cell.alignment = Alignment(horizontal="center")

    def write_data_row(r, label, year_vals, fmt="#,##0", font=None, fill=None):
        """행 쓰기 (year_vals = {year: 숫자값})"""
        c1 = ws.cell(row=r, column=1, value=label)
        c1.border = THIN
        c1.font = font or Font(size=10)
        if fill:
            c1.fill = fill
        for c_idx, yr in enumerate(year_cols):
            cell = ws.cell(row=r, column=c_idx + 2)
            cell.border = THIN
            cell.number_format = fmt
            cell.alignment = Alignment(horizontal="right")
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            v = year_vals.get(yr)
            if v is not None:
                cell.value = v

    def to_백만(year_vals):
        """원 단위 dict → 백만원 dict"""
        return {yr: round(v / 1e6) for yr, v in year_vals.items() if isinstance(v, (int, float))}

    def fn_to_dict(fn_key):
        """FnGuide 리스트 → {year: 값} dict (이미 백만원 단위)"""
        vals = fn_data.get(fn_key, [])
        d = {}
        for yr in year_cols:
            idx = fn_year_map.get(yr)
            if idx is not None and idx < len(vals) and vals[idx] is not None:
                d[yr] = round(vals[idx])
        return d

    row = 1

    # ── 섹션1: 손익계산서 요약 (자체 데이터) ──
    ws.cell(row=row, column=1, value=f"{company_name} 손익계산서 + EBITDA 검증").font = Font(bold=True, size=13)
    row += 1
    ws.cell(row=row, column=1, value="(단위: 백만원, 자체=DART 기반, FnGuide=교차검증)").font = Font(size=9, italic=True, color="666666")
    row += 2

    apply_header(row)
    row += 1

    # 손익계산서 전체 행 (백만원)
    for label, values in excel_data["is_rows"]:
        clean = label.replace("ㆍ", "").replace(" ", "").strip()
        is_section = label.startswith("[") or label.startswith("(") or "율" in clean
        vals_백만 = to_백만(values)

        if is_section and "율" in clean:
            # 비율 행 (%, 소수점)
            pct_vals = {yr: v for yr, v in values.items() if isinstance(v, (int, float))}
            write_data_row(row, label, pct_vals, fmt='0.0"%"')
        else:
            write_data_row(row, label, vals_백만,
                           font=Font(bold=True, size=10) if clean in ("매출액", "영업이익", "당기순이익", "EBITDA", "감가상각비") else None)
        row += 1

    row += 1

    # ── 섹션2: FnGuide EBITDA 검증 ──
    ws.cell(row=row, column=1, value="[FnGuide 교차검증]").font = Font(bold=True, size=11)
    ws.cell(row=row, column=1).fill = SECTION_FILL
    for c in range(2, len(year_cols) + 2):
        ws.cell(row=row, column=c).fill = SECTION_FILL
        ws.cell(row=row, column=c).border = THIN
    ws.cell(row=row, column=1).border = THIN
    row += 1

    write_data_row(row, "FnGuide 영업이익", fn_to_dict("영업이익"), fill=FN_FILL); row += 1
    write_data_row(row, "FnGuide 감가상각비", fn_to_dict("감가상각비"), fill=FN_FILL); row += 1
    write_data_row(row, "FnGuide 무형자산상각비", fn_to_dict("무형자산상각비"), fill=FN_FILL); row += 1

    fn_ebitda_dict = {yr: round(v) for yr, v in fn_ebitda_vals.items()}
    write_data_row(row, "FnGuide EBITDA (합산)", fn_ebitda_dict,
                   font=Font(bold=True, size=10), fill=FN_FILL); row += 1
    row += 1

    # 차이 행 (백만원)
    diff_vals = {}
    for yr in year_cols:
        our = excel_data["EBITDA"].get(yr)
        fn = fn_ebitda_vals.get(yr)
        if our is not None and fn is not None:
            diff_vals[yr] = round(our / 1e6 - fn)

    write_data_row(row, "EBITDA 차이 (자체-FnGuide)", diff_vals, fmt='+#,##0;-#,##0;"-"')
    # 차이 셀 색상 (백만원 ±5 이내 일치)
    for c_idx, yr in enumerate(year_cols):
        cell = ws.cell(row=row, column=c_idx + 2)
        d = diff_vals.get(yr)
        if d is not None:
            cell.font = DIFF_OK if abs(d) <= 5 else DIFF_WARN
    row += 2

    # 판정
    verdict = "✓ EBITDA 일치" if not any_diff else "⚠ 차이 발생 — FnGuide 감가상각비 분류 차이 가능 (유형+투자부동산+사용권 vs 전체상각비)"
    ws.cell(row=row, column=1, value=verdict).font = Font(bold=True, size=11,
                                                           color="008000" if not any_diff else "FF0000")

    # ── 시트2: 재무지표 검증 ──
    if metrics_result is not None:
        ws2 = wb.create_sheet("재무지표 검증")
        ws2.column_dimensions["A"].width = 24
        # 4개년 × (자체 / FnGuide / 차이%) = 12 컬럼 + 단위
        for c in range(2, 14):
            ws2.column_dimensions[chr(64 + c)].width = 12

        FILL_OK = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")  # 녹
        FILL_WARN = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # 노
        FILL_FAIL = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")  # 빨

        r2 = 1
        ws2.cell(row=r2, column=1, value=f"{company_name} 재무지표 검증 (DART 자체산출 vs FnGuide)").font = Font(bold=True, size=13)
        r2 += 1
        ws2.cell(row=r2, column=1, value="(단위: 백만원, %, 비율은 직접 계산 비교. ±5% 이내 OK / ±15% 이내 WARN / 그 외 FAIL)").font = Font(size=9, italic=True, color="666666")
        r2 += 2

        # 헤더: 항목 | (자체 4개년) | (FnGuide 4개년) | (차이% 4개년) | 단위
        headers = ["구 분"]
        for yr in ANNUAL_YEARS:
            headers.append(f"자체 {yr}")
        for yr in ANNUAL_YEARS:
            headers.append(f"FN {yr}")
        for yr in ANNUAL_YEARS:
            headers.append(f"차이% {yr}")
        headers.append("단위")
        for c, h in enumerate(headers, 1):
            cell = ws2.cell(row=r2, column=c, value=h)
            cell.font = Font(bold=True, size=10)
            cell.fill = HEADER_FILL
            cell.border = THIN
            cell.alignment = Alignment(horizontal="center")
        r2 += 1

        for item in metrics_result:
            label = item["label"]
            our = item["our"]
            fn = item["fn"]
            diff_pct = item["diff_pct"]
            status = item["status"]
            unit = item["unit"]

            cell = ws2.cell(row=r2, column=1, value=label)
            cell.border = THIN
            cell.font = Font(size=10)

            col_idx = 2
            # 자체 값
            for yr in ANNUAL_YEARS:
                v = our.get(yr)
                c2 = ws2.cell(row=r2, column=col_idx)
                c2.border = THIN
                c2.alignment = Alignment(horizontal="right")
                if isinstance(v, (int, float)):
                    c2.value = round(v, 2 if unit == "%" else 0)
                    c2.number_format = '0.00' if unit == "%" else '#,##0'
                col_idx += 1
            # FnGuide 값
            for yr in ANNUAL_YEARS:
                v = fn.get(yr)
                c2 = ws2.cell(row=r2, column=col_idx)
                c2.border = THIN
                c2.alignment = Alignment(horizontal="right")
                if isinstance(v, (int, float)):
                    c2.value = round(v, 2 if unit == "%" else 0)
                    c2.number_format = '0.00' if unit == "%" else '#,##0'
                col_idx += 1
            # 차이% (색상)
            for yr in ANNUAL_YEARS:
                v = diff_pct.get(yr)
                c2 = ws2.cell(row=r2, column=col_idx)
                c2.border = THIN
                c2.alignment = Alignment(horizontal="right")
                if isinstance(v, (int, float)):
                    c2.value = round(v, 2)
                    c2.number_format = '+0.00"%";-0.00"%";"-"'
                    s = status.get(yr)
                    if s == "OK":
                        c2.fill = FILL_OK
                    elif s == "WARN":
                        c2.fill = FILL_WARN
                    elif s == "FAIL":
                        c2.fill = FILL_FAIL
                col_idx += 1
            # 단위
            c2 = ws2.cell(row=r2, column=col_idx, value=unit)
            c2.border = THIN
            c2.alignment = Alignment(horizontal="center")
            c2.font = Font(size=9, color="666666")
            r2 += 1

        # 종합 판정
        r2 += 1
        all_status = []
        for item in metrics_result:
            for s in item["status"].values():
                if s not in ("n/a",):
                    all_status.append(s)
        n_ok = sum(1 for s in all_status if s == "OK")
        n_warn = sum(1 for s in all_status if s == "WARN")
        n_fail = sum(1 for s in all_status if s == "FAIL")
        total = len(all_status)
        summary = f"검증 요약: 총 {total}건 중 OK {n_ok} / WARN {n_warn} / FAIL {n_fail}"
        verdict_color = "008000" if n_fail == 0 and n_warn == 0 else ("E69900" if n_fail == 0 else "FF0000")
        ws2.cell(row=r2, column=1, value=summary).font = Font(bold=True, size=11, color=verdict_color)

    # 저장
    output_path = os.path.join(OUTPUT_DIR, f"{company_name}_EBITDA검증.xlsx")
    try:
        wb.save(output_path)
    except PermissionError:
        for i in range(1, 10):
            alt = os.path.join(OUTPUT_DIR, f"{company_name}_EBITDA검증_{i}.xlsx")
            try:
                wb.save(alt)
                output_path = alt
                break
            except PermissionError:
                continue
    wb.close()
    print(f"\n✓ 저장: {output_path}")


if __name__ == "__main__":
    main()
