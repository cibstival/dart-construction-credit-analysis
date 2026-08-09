# -*- coding: utf-8 -*-
"""
DART 사업보고서 본문 파싱 모듈
- 'II. 사업의 내용' 하위 섹션 추출 (매출 및 수주상황, 주요 제품, 원재료 등)
- 시공사분석 보고서의 서술문 강화에 사용
_organized by CIB
"""
import os
import re
import io
import sys
import time
import zipfile
import urllib.request

# 어떤 경로에서 실행/임포트되더라도 config.py를 찾도록 보장
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from config import DART_API_KEY, SCRIPT_DIR  # 인증키는 환경변수/.env에서 로드


def _urlopen_retry(url, timeout=30, max_retries=3):
    """공통 urlopen 재시도 헬퍼 (재무데이터_엑셀변환.dart_api_call 미러).
    3회 시도 + 지수형 backoff. 최종 실패 시 마지막 예외 re-raise."""
    last_exc = None
    for attempt in range(max_retries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.read()
        except Exception as e:
            last_exc = e
            if attempt < max_retries - 1:
                time.sleep(2 + attempt * 2)
    raise last_exc


def _pick_latest_rcept(candidates):
    """(rcept_no 리스트) 중 가장 최근 접수분 선택 — 기재정정 등 정정보고서가
    있으면 정정본(최신 rcept_no)이 우선된다. rcept_no는 접수일 prefix라 사전순 최대=최신."""
    if not candidates:
        return None
    return max(candidates)


def _fetch_business_report_rcept(corp_code, year):
    """해당 연도 사업보고서 접수번호 조회 (정정보고서 있으면 최신 정정본 우선)"""
    bgn = f"{year}0101"
    end = f"{int(year)+1}0401"
    url = (f"https://opendart.fss.or.kr/api/list.json?crtfc_key={DART_API_KEY}"
           f"&corp_code={corp_code}&bgn_de={bgn}&end_de={end}&pblntf_ty=A&page_count=30")
    try:
        import json
        data = json.loads(_urlopen_retry(url, timeout=30).decode("utf-8"))
        if data.get("status") != "000":
            return None
        candidates = [
            item["rcept_no"] for item in data.get("list", [])
            if "사업보고서" in item.get("report_nm", "")
            and f"{year}.12" in item.get("report_nm", "")
        ]
        return _pick_latest_rcept(candidates)
    except Exception:
        return None
    return None


def _fetch_periodic_report_rcept(corp_code, year, quarter):
    """연도+분기 정기보고서 rcept_no 조회.
    quarter: '1Q','2Q','3Q','4Q'. 4Q는 사업보고서, 1Q/3Q는 분기보고서, 2Q는 반기보고서.
    """
    if quarter == "4Q":
        return _fetch_business_report_rcept(corp_code, year)
    period_keyword = {
        "1Q": (f"{year}.03", "분기보고서"),
        "2Q": (f"{year}.06", "반기보고서"),
        "3Q": (f"{year}.09", "분기보고서"),
    }.get(quarter)
    if not period_keyword:
        return None
    period_str, report_type = period_keyword
    bgn = f"{year}0101"
    end = f"{int(year)+1}0601"
    url = (f"https://opendart.fss.or.kr/api/list.json?crtfc_key={DART_API_KEY}"
           f"&corp_code={corp_code}&bgn_de={bgn}&end_de={end}&pblntf_ty=A&page_count=30")
    try:
        import json
        data = json.loads(_urlopen_retry(url, timeout=30).decode("utf-8"))
        if data.get("status") != "000":
            return None
        candidates = [
            item["rcept_no"] for item in data.get("list", [])
            if report_type in item.get("report_nm", "")
            and period_str in item.get("report_nm", "")
        ]
        return _pick_latest_rcept(candidates)
    except Exception:
        return None
    return None


def _decode_report_bytes(data):
    """보고서 raw bytes → str 디코딩 (인코딩 자동 감지).
    1) 선두부의 charset/encoding 선언 확인 (meta charset / xml encoding)
    2) 선언 없으면 utf-8 시도 → 대체문자(U+FFFD) 비율 > 0.1%면 cp949 재시도
       → 대체문자 적은 쪽 채택."""
    if not data:
        return ""
    head = data[:2000]
    m = re.search(rb"""(?:charset|encoding)\s*=\s*["']?\s*([A-Za-z0-9_\-]+)""",
                  head, re.IGNORECASE)
    if m:
        enc = m.group(1).decode("ascii", "ignore").lower()
        if enc in ("euc-kr", "euckr", "cp949", "ms949", "ks_c_5601-1987", "ksc5601"):
            return data.decode("cp949", errors="replace")
        if enc in ("utf-8", "utf8"):
            return data.decode("utf-8", errors="replace")
    text_utf8 = data.decode("utf-8", errors="replace")
    bad_utf8 = text_utf8.count("�")
    if bad_utf8 and len(text_utf8) and bad_utf8 / len(text_utf8) > 0.001:
        text_cp949 = data.decode("cp949", errors="replace")
        if text_cp949.count("�") < bad_utf8:
            return text_cp949
    return text_utf8


def _download_report_html(rcept_no):
    """document.xml ZIP 다운로드 → 메인 XML 텍스트 반환"""
    url = f"https://opendart.fss.or.kr/api/document.xml?crtfc_key={DART_API_KEY}&rcept_no={rcept_no}"
    try:
        zip_data = _urlopen_retry(url, timeout=30)
        if zip_data[:2] != b"PK":
            return None
        zf = zipfile.ZipFile(io.BytesIO(zip_data))
        # 메인 파일: rcept_no.xml (서브파일 _007XX 제외)
        main_file = None
        for name in zf.namelist():
            if name.endswith(".xml") and "_" not in name.replace(rcept_no, "").replace(".xml", ""):
                main_file = name
                break
        if not main_file:
            main_file = zf.namelist()[0]
        with zf.open(main_file) as f:
            return _decode_report_bytes(f.read())
    except Exception:
        return None


def _section_text(content, start, end):
    """위치 범위의 텍스트만 추출"""
    section = content[start:end]
    clean = re.sub(r"<[^>]+>", "\n", section)
    lines = [l.strip() for l in clean.split("\n") if l.strip()]
    return lines


def _xbrl_member_short(acode):
    """XBRL ACODE에서 의미있는 Member 식별자만 추출.
    예: 'entity01524093_AlbatrossKFirstCoLtdMember...OfCounterparties...'
        → 'AlbatrossKFirstCoLtd' (Counterparty member)
    여러 차원이 있을 수 있으니 첫 Member 토큰 + 차원 종류 라벨도 같이 반환.
    """
    if not acode:
        return None
    # 차원별 Member 추출
    members = []
    for m in re.finditer(r'([A-Z][A-Za-z0-9]+)Member(?:Of([A-Z][A-Za-z0-9]+)Member)?', acode):
        ident = m.group(1)
        dim = m.group(2)
        # entity, ifrs- 등 일반 prefix 제외
        if ident.lower() in ("ifrs", "entity"):
            continue
        members.append((ident, dim or ""))
    return members or None


def _table_to_markdown(html_table):
    """<TABLE> HTML 블록을 마크다운 형식 행 리스트로 변환.
    각 행은 `| cell | cell | ... |` 형태. 빈 셀은 `-`.

    DART XBRL 셀 종류:
    - <TD>/<TH>: 헤더/라벨 셀
    - <TE>: 값 셀 (ACODE 속성에 XBRL Member 식별자 포함)

    XBRL pivoted wide tables 대응:
    - COLSPAN > 1 셀은 `text[col1-col2]` 위치 범위 명시
    - 같은 행에서 같은 텍스트 셀이 연속(3+)이면 `text[col_start-col_end]` 으로 RLE 압축
    - <TE> 값 셀은 ACODE의 Member 식별자가 있으면 `value@col~Member` 형식으로 보강
    """
    rows = []
    tr_pat = re.compile(r"<TR[^>]*>(.*?)</TR>", re.IGNORECASE | re.DOTALL)
    cell_pat = re.compile(r"<(T[DHE])([^>]*)>(.*?)</T[DHE]>", re.IGNORECASE | re.DOTALL)
    # ROWSPAN carry: {col_start(1-based): [remaining_rows, text, colspan, hint]}
    carry = {}
    for tm in tr_pat.finditer(html_table):
        tr_inner = tm.group(1)
        cells = []  # (text, colspan, rowspan, member_hint)
        for cm in cell_pat.finditer(tr_inner):
            tag = cm.group(1).upper()
            attrs = cm.group(2)
            inner = cm.group(3)
            cs_m = re.search(r'COLSPAN\s*=\s*"?(\d+)"?', attrs, re.IGNORECASE)
            colspan = int(cs_m.group(1)) if cs_m else 1
            rs_m = re.search(r'ROWSPAN\s*=\s*"?(\d+)"?', attrs, re.IGNORECASE)
            rowspan = int(rs_m.group(1)) if rs_m else 1
            text = re.sub(r"<[^>]+>", " ", inner)
            text = text.replace("&nbsp;", " ").replace("　", " ")
            text = re.sub(r"\s+", " ", text).strip()
            text = text.replace("|", "/")
            if not text:
                text = "-"
            if len(text) > 80:
                text = text[:77] + "..."
            # <TE> 값 셀의 ACODE에서 Member 추출 (lender/period 등 의미 단서)
            member_hint = ""
            if tag == "TE":
                acode_m = re.search(r'ACODE\s*=\s*"([^"]*)"', attrs, re.IGNORECASE)
                if acode_m:
                    members = _xbrl_member_short(acode_m.group(1))
                    if members:
                        # 가장 첫 (가장 안쪽) Member만 표시
                        ident, dim = members[0]
                        member_hint = f"~{ident}"
            cells.append((text, max(1, colspan), max(1, rowspan), member_hint))
        if not cells and not carry:
            continue
        # ── grid-fill: ROWSPAN carry 셀을 같은 컬럼 위치에 삽입 (colspan fill과 병행) ──
        placed = []  # (text, colspan, hint)
        next_carry = {}
        col = 1  # 1-based
        ci = 0
        while ci < len(cells) or any(c >= col for c in carry):
            if col in carry:
                remaining, c_text, c_cs, c_hint = carry[col]
                placed.append((c_text, c_cs, c_hint))
                if remaining > 1:
                    next_carry[col] = [remaining - 1, c_text, c_cs, c_hint]
                col += c_cs
                continue
            if ci < len(cells):
                text, cs, rs, hint = cells[ci]
                ci += 1
                placed.append((text, cs, hint))
                if rs > 1:
                    next_carry[col] = [rs - 1, text, cs, hint]
                col += cs
                continue
            # 남은 셀 없음 — 오른쪽에 남은 carry가 있으면 그 위치로 점프
            right_carries = [c for c in carry if c > col]
            if not right_carries:
                break
            col = min(right_carries)
        carry = next_carry
        if not placed:
            continue
        # 위치 인덱스 계산하면서 출력 형식 빌드
        out_cells = []
        col_pos = 0  # 1-based
        for text, cs, hint in placed:
            col_start = col_pos + 1
            col_end = col_pos + cs
            suffix = hint if hint else ""
            if cs == 1:
                out_cells.append(f"{text}@{col_start}{suffix}")
            else:
                out_cells.append(f"{text}[col{col_start}-{col_end}]{suffix}")
            col_pos = col_end
        # 같은 텍스트(@무관) 연속 셀 RLE 압축 — Member hint 다르면 합치지 않음
        def _split_meta(cell):
            """cell → (text, member_hint)"""
            text_part = cell.split("@")[0].split("[col")[0]
            hint_part = ""
            if "~" in cell:
                hint_part = cell.split("~", 1)[1]
            return text_part, hint_part
        compressed = []
        i = 0
        while i < len(out_cells):
            cur = out_cells[i]
            cur_text, cur_hint = _split_meta(cur)
            j = i + 1
            while j < len(out_cells):
                nt, nh = _split_meta(out_cells[j])
                if nt != cur_text or nh != cur_hint:
                    break
                j += 1
            if j - i >= 3 and not cur_hint:
                # 연속 3개 이상 + hint 없으면 RLE
                first_pos = cur.split("@")[1].split("~")[0] if "@" in cur else cur.split("[col")[1].rstrip("]").split("-")[0].split("]")[0]
                last_cell = out_cells[j-1]
                if "@" in last_cell:
                    last_pos = last_cell.split("@")[1].split("~")[0]
                else:
                    last_pos = last_cell.split("[col")[1].rstrip("]").split("-")[1].split("]")[0]
                compressed.append(f"{cur_text}[col{first_pos}-{last_pos}]")
            else:
                for k in range(i, j):
                    compressed.append(out_cells[k])
            i = j
        rows.append("| " + " | ".join(compressed) + " |")
    return rows


def _section_text_with_tables(content, start, end):
    """위치 범위의 텍스트 추출. `<TABLE>` 블록은 마크다운 형식 행으로 보존,
    그 외 영역은 기존 _section_text 방식(태그→줄바꿈)으로 평탄화.

    LLM이 표 데이터의 행/열 alignment를 정확히 읽도록 셀 인덱스 대응을 유지.
    빈 셀(`<TD></TD>`)도 `-`로 보존되어 포지션 매칭이 가능.
    """
    section = content[start:end]
    table_pat = re.compile(r"<TABLE[^>]*>.*?</TABLE>", re.IGNORECASE | re.DOTALL)
    tables = list(table_pat.finditer(section))

    parts = []
    last_end = 0
    for tm in tables:
        # 표 이전 영역 (외곽 텍스트)
        before = section[last_end:tm.start()]
        before_clean = re.sub(r"<[^>]+>", "\n", before)
        for l in before_clean.split("\n"):
            l = l.strip()
            if l:
                parts.append(l)
        # 표 영역 → 마크다운 표
        parts.extend(_table_to_markdown(tm.group(0)))
        last_end = tm.end()
    # 마지막 표 이후 영역
    after = section[last_end:]
    after_clean = re.sub(r"<[^>]+>", "\n", after)
    for l in after_clean.split("\n"):
        l = l.strip()
        if l:
            parts.append(l)
    return parts


def _detect_sales_unit_multiplier(lines, header_scan=40):
    """헤더에서 단위 감지 → 백만원 기준 승수 반환.
    억원 → 100, 천원 → 0.001, 원 → 1e-6, 백만원/기본 → 1.0
    """
    for i in range(min(header_scan, len(lines))):
        l = lines[i].replace(" ", "")
        if "단위" in l or "(억원" in l or "(백만원" in l:
            if "억원" in l:
                return 100.0
            if "천원" in l:
                return 0.001
            if "백만원" in l or "백만" in l:
                return 1.0
            if re.search(r"\(\s*원[,\s)]", l):
                return 1e-6
    return 1.0


def _parse_sales_table(lines):
    """
    매출실적 표 파싱 — 구조별 dispatch.
    1) 헤더 분석: period_count(3/4), has_ratios, region_split 여부
    2) 구조에 맞는 파서 호출
    반환: [{'segment', 'region', 'amounts': [N periods], 'ratios': [N periods]}]
    금액은 모두 백만원 단위로 정규화.
    """
    # ── 연결/별도 이중 표 감지: 별도기준 표 이전까지만 파싱 ──
    # "2) 별도기준" 또는 "2) 별도재무" 등의 패턴으로 별도 표 경계 감지
    for i, l in enumerate(lines):
        clean = l.strip().replace(" ", "")
        if re.match(r"^[2-9]\)", clean) and ("별도" in clean or "개별" in clean):
            lines = lines[:i]
            break

    # ── 헤더 분석 ──
    header_scan = min(40, len(lines))
    # 제N기 패턴 카운트 — 짧은 헤더 행만 (설명 문장의 '제N기~' 카운트 방지)
    ki_count = sum(
        1 for i in range(header_scan)
        if re.search(r"제\s*\d+\s*기", lines[i].replace(" ", ""))
        and len(lines[i].strip()) < 40
    )
    # YYYY년 패턴 카운트
    year_count = sum(
        1 for i in range(header_scan)
        if re.fullmatch(r"\d{4}년(?:\d분기)?", lines[i].replace(" ", ""))
    )
    # 헤더 미감지 시 기본 3기간, 감지되면 2기간 표도 허용 (min 2)
    detected_periods = max(ki_count, year_count)
    period_count = detected_periods if detected_periods >= 2 else 3
    period_count = min(period_count, 5)

    # 비율/비중/구성비 컬럼 헤더 감지 (회사별 표기 차이: '비율'(디엘건설) vs '비중'(두산에너빌리티))
    # 긴 서술 문장에 포함된 '비율' 오탐 방지 위해 ki_count와 동일한 short-length 필터 적용
    has_ratios = any(
        lines[i].replace(" ", "") in ("비율", "비율(%)", "비중", "비중(%)",
                                       "구성비", "구성비(%)")
        or (("비율" in lines[i] or "구성비" in lines[i])
            and len(lines[i].strip()) < 40)
        for i in range(header_scan)
    )

    # 국내/해외 region split 여부 (헤더 이후 넓은 범위 탐색)
    has_region = False
    for i in range(min(header_scan + 150, len(lines))):
        if lines[i].strip() in ("국내", "해외", "내수", "수출"):
            has_region = True
            break

    # 계층 깊이 감지: "매출유형" / "매출 유형" 헤더 → 3-level → top-level 우선
    # "품목" 만 있는 경우 → 2-level → nested 우선
    has_middle_level = False
    for i in range(header_scan):
        clean = lines[i].replace(" ", "")
        if clean in ("매출유형", "사업영역"):
            has_middle_level = True
            break
    prefer_top_segment = has_middle_level

    unit_mult = _detect_sales_unit_multiplier(lines)

    # ── 파서 실행 ──
    if has_region:
        rows = _parse_sales_v1_region_np(lines, has_ratios, period_count, prefer_top_segment)
    else:
        rows = _parse_sales_v2_noregion(lines, has_ratios, period_count)

    # 전 기간 금액이 0인 행 제거 (대시(-)만 있는 미실현 부문 — 합계엔 영향 없으나
    # 시트에 빈 부문 행으로 노출되는 노이즈. 한 기간이라도 값 있으면 보존).
    rows = [r for r in rows if any((a or 0) != 0 for a in (r.get("amounts") or []))]

    # 단위 정규화 (→ 백만원)
    if unit_mult != 1.0:
        for r in rows:
            r["amounts"] = [a * unit_mult for a in r["amounts"]]
    return rows


def _num(s):
    """숫자 파싱 — 괄호 음수 허용, 연도 거부.
    연도 거부는 원문이 콤마/소수점 없는 '순수 4자리 숫자'인 경우에만 적용
    (예: '2,027'은 콤마 서식이 있으므로 금액으로 인정)."""
    raw = s.strip()
    # 순수 4자리(콤마/소수점 등 서식 없음) + 연도 범위 → 연도로 간주해 거부
    year_like = bool(re.fullmatch(r"(19|20)\d{2}", raw))
    s = raw.replace(",", "").replace("%", "").strip()
    if s.startswith("(") and s.endswith(")"):
        inner = s[1:-1]
        if re.match(r"^-?[\d.]+$", inner):
            try:
                return -float(inner)
            except ValueError:
                return None
    if re.match(r"^-?[\d.]+$", s):
        try:
            v = float(s)
            if year_like and 1990 <= v <= 2100:
                return None
            return v
        except ValueError:
            return None
    return None


def _parse_sales_v1_region_np(lines, has_ratios, n, prefer_top_segment=False):
    """구조1 일반화: 사업부문 → (옵션 설명) → 국내/해외 → N기간.
    region-less segment(HDC 외주주택 등)도 핸들: segment 후 8라인 내 숫자 블록만 발견되면 region='전체'.
    """
    expected = n * (2 if has_ratios else 1)
    REGION_KEYS = {"국내", "해외", "내수", "수출"}
    # 주의: 비교는 공백 제거(s_clean) 후 이뤄지므로 SKIP 항목은 모두 공백 없는 형태로 유지
    SKIP = {
        "국내", "해외", "합계", "내수", "수출", "구분", "금액", "비율", "단위",
        "사업부문", "비고", "품목", "유형", "부문", "회사", "사업구분",
        "매출액", "매출실적", "매출", "사업본부",
        "매출현황", "사업영역", "구매금액", "소계",
        "단순합계", "연결조정", "연결합계", "조정및제거", "내부거래제거",
        "내부거래",
        "비중", "총합계", "전체합계",
    }

    def is_seg(s):
        if not s:
            return False
        s_clean = s.replace(" ", "")
        if s_clean in SKIP or s_clean in REGION_KEYS:
            return False
        if len(s_clean) < 2 or len(s_clean) > 22:
            return False
        if any(c.isdigit() for c in s):
            return False
        if not re.match(r"^[가-힣a-zA-Z/·&\- ]+$", s):
            return False
        return True

    results = []
    current_segment = None
    found_total = False  # 합계 행 발견 여부 (자회사 표 경계 감지용)
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if (line.startswith(("나. 수주", "다. 수주", "라. 수주"))
                and len(line) <= 20):
            break
        # 자회사 표 경계 감지: "N) 회사명" 패턴 (예: "2) 자이에스앤디")
        # 단, 첫 번째("1)") 표는 통과시키고 2번째부터 break
        if re.match(r"^[2-9]\)", line) and results:
            break
        # 합계 이후 새 단위/헤더 등장 시 break (자회사 표 시작)
        line_nospace = line.replace(" ", "")
        # 합계/총계 행을 만나면 직전 segment의 region 수집은 이미 끝났음.
        # 이후 나오는 전체합계(총계) 블록의 국내/해외 행이 마지막 segment에
        # 잘못 귀속되어 매출이 ~2배로 부풀려지는 것을 막기 위해 current_segment 리셋.
        # (부문별 소계 '합계' 행 직후엔 다음 부문 헤더가 와서 재설정되므로 안전)
        if line_nospace in ("합계", "총계", "총합계", "전체합계"):
            found_total = True
            current_segment = None
        if found_total and line_nospace.startswith("(단위"):
            break
        if is_seg(line):
            # pending_segment 전략:
            # - prefer_top_segment=True → 첫 seg 유지 (nested 무시)
            # - prefer_top_segment=False → 가장 마지막(최심) seg 사용
            pending_segment = line.replace(" ", "")
            found_end = False
            for j in range(i + 1, min(i + 8, len(lines))):
                nxt = lines[j].strip()
                # nested segment: prefer_top이 아니면 override
                if is_seg(nxt):
                    if not prefer_top_segment:
                        pending_segment = nxt.replace(" ", "")
                    continue
                if nxt in REGION_KEYS:
                    current_segment = pending_segment
                    i = j  # region 라인으로 점프
                    found_end = True
                    break
                if _num(nxt) is not None:
                    # region 없이 바로 숫자 → region-less 처리
                    current_segment = pending_segment
                    cells = []
                    for k in range(j, min(j + expected + 5, len(lines))):
                        v = _num(lines[k])
                        if v is not None:
                            cells.append(v)
                            if len(cells) >= expected:
                                break
                        else:
                            if cells and lines[k].strip() in ("-", "", "_"):
                                continue
                            break
                    if len(cells) >= n:
                        if has_ratios and len(cells) >= n * 2:
                            amounts = [cells[k * 2] for k in range(n)]
                            ratios = [cells[k * 2 + 1] for k in range(n)]
                        else:
                            amounts = cells[:n]
                            ratios = [0.0] * n
                        results.append({
                            "segment": current_segment,
                            "region": "전체",
                            "amounts": amounts,
                            "ratios": ratios,
                        })
                    i = j + len(cells)
                    found_end = True
                    break
            if found_end:
                continue
        if line in REGION_KEYS and current_segment:
            cells = []
            pre_skip = 0  # 숫자 시작 전 description 라인 스킵 카운트
            for j in range(i + 1, min(i + expected + 10, len(lines))):
                raw = lines[j].strip()
                v = _num(raw)
                if v is not None:
                    cells.append(v)
                    if len(cells) >= expected:
                        break
                elif raw in ("-", "_"):
                    # region 행 진입 후의 대시(-)는 해당 기간 값 0을 의미.
                    # skip하면 컬럼이 밀려 정렬이 깨지고(예: [42991,-,11547,-] →
                    # [42991,11547]로 1·3분기가 0·1분기로 오정렬), 수집 개수가
                    # expected 미만이면 행 자체가 누락됨. 0.0으로 위치 보존.
                    cells.append(0.0)
                    if len(cells) >= expected:
                        break
                else:
                    if cells:
                        if raw == "":
                            continue
                        break
                    # 첫 숫자 전: 회사명/제품설명 라인 최대 4개 허용
                    if raw in REGION_KEYS or is_seg(raw):
                        break  # 다른 segment/region 만나면 종료
                    pre_skip += 1
                    if pre_skip > 4:
                        break
            if len(cells) >= n:
                if has_ratios and len(cells) >= n * 2:
                    amounts = [cells[k * 2] for k in range(n)]
                    ratios = [cells[k * 2 + 1] for k in range(n)]
                else:
                    amounts = cells[:n]
                    ratios = [0.0] * n
                results.append({
                    "segment": current_segment,
                    "region": line,
                    "amounts": amounts,
                    "ratios": ratios,
                })
                # 다음 탐색: region 이후 pre_skip + cells 만큼 진전
                i = i + 1 + pre_skip + len(cells)
                continue
        i += 1
    return results


def _is_sales_to_order_boundary(line):
    """매출실적 표 파싱을 멈춰야 하는 '수주' 섹션 경계 헤더인지 판정.
    매출표 다음에 오는 수주상황 표(발주처/계약금액)가 매출 부문으로 잘못
    유입되는 것을 막는다. 회사별 번호 표기 차이를 모두 흡수:
    - 가./나./다./라. 수주...        (현대건설/SK에코 등)
    - 1)/2)/3) 수주... , (1) 수주...  (디엘건설 '2) 수주 및 판매전략', '3) 수주상황')
    - 수주상황/수주현황/수주및판매/수주실적 로 시작하는 짧은 헤더
    """
    s = line.strip()
    if not s or len(s) > 25:
        return False
    if re.match(r"^[가-하]\.\s*수주", s):
        return True
    if re.match(r"^\(?\d+\)\s*수주", s):
        return True
    s_ns = s.replace(" ", "")
    if s_ns.startswith(("수주상황", "수주현황", "수주및판매", "수주실적")):
        return True
    return False


def _parse_sales_v2_noregion(lines, has_ratios, n):
    """구조2: 국내/해외 구분 없음 — segment 라벨 직후 바로 N기간 값 (HL D&I 등).
    3-level 구조(사업부문→매출유형→소계)도 지원: segment 직후 매출유형 라벨이면 소계 행의 숫자를 사용.
    """
    expected = n * (2 if has_ratios else 1)
    # 주의: 비교는 공백 제거(s_clean) 후 이뤄지므로 SKIP 항목은 모두 공백 없는 형태로 유지.
    # 국내/해외/내수/수출: region 라벨이 segment명으로 오인되는 것 방지.
    SKIP = {
        "합계", "구분", "금액", "비율", "단위", "사업부문", "비고", "품목",
        "유형", "부문", "회사", "사업구분", "매출액", "매출실적",
        "사업본부", "소계",
        "단순합계", "연결조정", "연결합계", "내부거래제거", "내부거래",
        "비중", "총합계", "전체합계",
        "국내", "해외", "내수", "수출",
    }
    # 매출유형 sub-label (3-level 구조 감지용)
    SALES_TYPE_LABELS = {"상품", "제품", "용역", "기타", "임대", "분양", "수수료"}

    def is_seg(s):
        if not s:
            return False
        s_clean = s.replace(" ", "")
        if s_clean in SKIP:
            return False
        if len(s_clean) < 2 or len(s_clean) > 22:
            return False
        if any(c.isdigit() for c in s):
            return False
        if not re.match(r"^[가-힣a-zA-Z/·&\- ]+$", s):
            return False
        return True

    results = []
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if _is_sales_to_order_boundary(line):
            break
        if is_seg(line):
            # 3-level 구조 감지: segment 직후 라인이 매출유형 sub-label인지 확인
            next_line = lines[i + 1].strip() if i + 1 < len(lines) else ""
            if next_line in SALES_TYPE_LABELS:
                # 소계 행을 찾아서 숫자 수집
                cells = []
                end_j = i + 1
                for j in range(i + 1, min(i + 80, len(lines))):
                    raw_nospace = lines[j].replace(" ", "").strip()
                    if raw_nospace in ("소계", "소 계"):
                        # 소계 행 다음 숫자 수집 (대시=0 허용)
                        for k in range(j + 1, min(j + expected + 3, len(lines))):
                            raw_val = lines[k].strip()
                            v = _num(raw_val)
                            if v is not None:
                                cells.append(v)
                                if len(cells) >= expected:
                                    break
                            elif raw_val == "-":
                                cells.append(0.0)
                                if len(cells) >= expected:
                                    break
                            else:
                                if cells:
                                    break
                        end_j = j + 1 + len(cells)
                        break
                    # 다른 segment나 합계를 만나면 소계 없이 종료
                    if is_seg(lines[j].strip()) and lines[j].strip() not in SALES_TYPE_LABELS:
                        break
                    if raw_nospace.startswith("합계"):
                        break
                if len(cells) >= n:
                    if has_ratios and len(cells) >= n * 2:
                        amounts = [cells[k * 2] for k in range(n)]
                        ratios = [cells[k * 2 + 1] for k in range(n)]
                    else:
                        amounts = cells[:n]
                        ratios = [0.0] * n
                    results.append({
                        "segment": line.replace(" ", ""),
                        "region": "전체",
                        "amounts": amounts,
                        "ratios": ratios,
                    })
                    i = end_j
                    continue
                # 소계를 못 찾으면 일반 로직으로 fallthrough
            # 일반 로직: 다음 몇 개 숫자 수집
            cells = []
            non_num_skip = 0
            for j in range(i + 1, min(i + expected + 6, len(lines))):
                raw = lines[j].strip()
                v = _num(raw)
                if v is not None:
                    cells.append(v)
                    non_num_skip = 0
                    if len(cells) >= expected:
                        break
                elif raw in ("-", "_") and cells:
                    # 수집 시작 후의 대시(-)는 해당 기간 값 0을 의미.
                    # skip하면 컬럼이 밀려 수집 개수가 부족해져 행 전체가
                    # 누락됨(예: 디엘건설 분양공사 [31077,-,815]). 0.0으로 위치 보존.
                    cells.append(0.0)
                    non_num_skip = 0
                    if len(cells) >= expected:
                        break
                else:
                    if cells:
                        break
                    non_num_skip += 1
                    if non_num_skip > 1:
                        break
            if len(cells) >= n:
                if has_ratios and len(cells) >= n * 2:
                    amounts = [cells[k * 2] for k in range(n)]
                    ratios = [cells[k * 2 + 1] for k in range(n)]
                else:
                    amounts = cells[:n]
                    ratios = [0.0] * n
                results.append({
                    "segment": line.replace(" ", ""),
                    "region": "전체",
                    "amounts": amounts,
                    "ratios": ratios,
                })
                i += 1 + len(cells)
                continue
        i += 1
    return results


def _parse_sales_extras(lines):
    """매출실적 표의 '내부거래'/'합계' 행 파싱.
    스코프: "가. 매출실적" 섹션부터 "나." 다음 소섹션 직전까지 (다른 표의 '합계' 혼동 방지).
    반환: {'internal': [a1,a2,a3], 'totals': [t1,t2,t3], 'subtotals': [s1,s2,s3]}
    """
    result = {"internal": None, "totals": None, "subtotals": None}

    # 매출실적 섹션 범위
    scope_start = 0
    scope_end = len(lines)
    for i, l in enumerate(lines):
        clean = l.strip()
        if clean.startswith("가.") and ("매출실적" in clean or "매출" in clean):
            scope_start = i
            break
    for i in range(scope_start + 1, len(lines)):
        clean = lines[i].strip()
        if clean.startswith(("나.", "다.")) or "수주상황" in clean or "수주 및 판매" in clean:
            scope_end = i
            break

    def _parse_num(s):
        s = s.replace(",", "").replace("%", "").replace("(", "-").replace(")", "").strip()
        if not s or s == "-":
            return None
        try:
            return float(s)
        except ValueError:
            return None

    def _collect_nums_after(start_idx, count=6):
        """대시/빈 셀을 허용하며 숫자 수집 (연속 3개 이상 비-숫자면 종료)."""
        nums = []
        gap = 0
        for j in range(start_idx + 1, min(start_idx + count * 3 + 5, scope_end)):
            raw = lines[j].strip()
            v = _parse_num(raw)
            if v is not None:
                nums.append(v)
                gap = 0
                if len(nums) >= count:
                    break
            else:
                if raw == "-" or raw == "":
                    gap += 1
                    if gap >= 4:
                        break
                else:
                    # 다른 행/텍스트 시작 → 종료
                    break
        return nums

    for i in range(scope_start, scope_end):
        clean = lines[i].replace(" ", "").strip()
        if clean in ("소계", "소 계", "소계계") and result["subtotals"] is None:
            nums = _collect_nums_after(i, 6)
            if len(nums) >= 3:
                result["subtotals"] = [nums[0], nums[2], nums[4]] if len(nums) >= 6 else nums[:3]
        elif ("내부거래" in clean) and result["internal"] is None:
            nums = _collect_nums_after(i, 6)
            if len(nums) >= 3:
                result["internal"] = [nums[0], nums[2], nums[4]] if len(nums) >= 6 else nums[:3]
        elif clean in ("합계", "총계") and result["totals"] is None:
            nums = _collect_nums_after(i, 6)
            if len(nums) >= 3:
                result["totals"] = [nums[0], nums[2], nums[4]] if len(nums) >= 6 else nums[:3]
    return result


def aggregate_sales_by_segment(sales_table, canonical_segments=None):
    """국내/해외 region 분리 행을 segment 별로 합산.
    canonical_segments가 주어지면 segment 이름을 canonical 중 매칭되는 것으로 정규화
    (slash 앞 prefix 일치 우선, 전체 substring fallback).
    반환: [{"segment": str, "amounts": [a1,a2,a3], "ratios": [r1,r2,r3]}, ...]
    """
    if not sales_table:
        return []

    def _normalize(seg):
        if not canonical_segments:
            return seg
        if seg in canonical_segments:
            return seg
        seg_prefix = seg.split("/")[0]
        for c in canonical_segments:
            c_prefix = c.split("/")[0]
            if seg_prefix == c_prefix:
                return c
        for c in canonical_segments:
            if seg in c or c in seg:
                return c
        return seg  # unmatched → 원본 유지

    # 컬럼 수 동적 감지 — 사업보고서 3컬럼, 분기보고서 4컬럼([당분기,전년동기,전기,전전기]) 모두 보존
    n_cols = max((len(row.get("amounts") or []) for row in sales_table), default=3)
    n_cols = max(n_cols, 3)

    agg = {}
    order = []
    for row in sales_table:
        raw_seg = row.get("segment", "")
        if not raw_seg:
            continue
        seg = _normalize(raw_seg)
        amounts = row.get("amounts") or []
        ratios = row.get("ratios") or []
        if seg not in agg:
            agg[seg] = {"amounts": [0.0] * n_cols, "ratios": [0.0] * n_cols}
            order.append(seg)
        for i in range(min(n_cols, len(amounts))):
            try:
                agg[seg]["amounts"][i] += float(amounts[i] or 0)
            except (ValueError, TypeError):
                pass
        for i in range(min(n_cols, len(ratios))):
            try:
                agg[seg]["ratios"][i] += float(ratios[i] or 0)
            except (ValueError, TypeError):
                pass
    return [{"segment": seg, **agg[seg]} for seg in order]


def fetch_multi_period_sales(corp_code, year, quarter):
    """시트5 매출구성용 다중 기간 매출 병합.

    기간 구성:
    - Q4(사업보고서): [cur_Y, cur_Y-1, cur_Y-2, cur_Y-3] 4개 연간
      당기 사업보고서(3기간) + 전전년 사업보고서(idx1 = cur_Y-3)
    - Q1/2/3: [cur_Q, prev_Y_Q, cur_Y-1, cur_Y-2, cur_Y-3] 5개 혼합
      당기 분기보고서(cur_Q, cur_Y-1, cur_Y-2) + 전년동기 분기보고서(idx0 = prev_Y_Q, idx2 = cur_Y-3)

    Segment 정규화: 당기 보고서 segment를 canonical로 사용 (slash prefix 매칭).
    Totals: `sales_extras.totals` (내부거래 차감 후) 우선, 없으면 segment 합.
    """
    year = str(year)
    cur_int = int(year)

    def _label_q(y, q):
        q_kor = {"1Q": "1분기", "2Q": "2분기", "3Q": "3분기", "4Q": "4분기"}[q]
        return f"{y}년 {q_kor}"

    def _label_y(y):
        return f"{y}년"

    # 1) 당기 보고서 — 매출/수주만 필요. borrowings는 시트6 전용으로 별도 호출.
    cur_data = fetch_business_sections_by_period(corp_code, year, quarter,
                                                  include_borrowings=False)
    if not cur_data:
        return None
    cur_agg = aggregate_sales_by_segment(cur_data.get("sales_table", []))
    cur_extras = cur_data.get("sales_extras") or {}
    cur_backlog = (cur_data.get("order_backlog") or {}).get("total")
    canonical = [s["segment"] for s in cur_agg]

    # period 스펙 수립: (label, source_key, idx_in_source, kind)
    # source_key: 'cur' or 'prev_q' or 'hist'
    period_specs = []
    if quarter == "4Q":
        period_specs.append((_label_y(year), "cur", 0, "y"))
        period_specs.append((_label_y(str(cur_int - 1)), "cur", 1, "y"))
        period_specs.append((_label_y(str(cur_int - 2)), "cur", 2, "y"))
        # 가장 과거: cur_Y-2 사업보고서의 idx1 = cur_Y-3
        period_specs.append((_label_y(str(cur_int - 3)), "hist", 1, "y"))
    else:
        # 분기보고서 매출실적 표 컬럼 수에 따라 매핑
        # 4컬럼 = [당분기, 전년동기, 전기연간, 전전기연간] (예: DL이앤씨 2026 1Q = [2026 1Q, 2025 1Q, 2025년, 2024년])
        # 3컬럼 = [당분기, 전기연간, 전전기연간] (전년동기 미보고 회사)
        n_cur = len(cur_agg[0]["amounts"]) if cur_agg else 3
        if n_cur >= 4:
            period_specs.append((_label_q(year, quarter), "cur", 0, "q"))             # 당분기
            period_specs.append((_label_q(str(cur_int - 1), quarter), "cur", 1, "q"))  # 전년동기
            period_specs.append((_label_y(str(cur_int - 1)), "cur", 2, "y"))          # 전기 연간
            period_specs.append((_label_y(str(cur_int - 2)), "cur", 3, "y"))          # 전전기 연간
            period_specs.append((_label_y(str(cur_int - 3)), "prev_q", 3, "y"))       # 전전전기 = prev_q idx3
        else:
            period_specs.append((_label_q(year, quarter), "cur", 0, "q"))
            period_specs.append((_label_q(str(cur_int - 1), quarter), "prev_q", 0, "q"))
            period_specs.append((_label_y(str(cur_int - 1)), "cur", 1, "y"))
            period_specs.append((_label_y(str(cur_int - 2)), "cur", 2, "y"))
            # 가장 과거: prev_q 보고서의 idx2 (= cur_Y-3 연간)
            period_specs.append((_label_y(str(cur_int - 3)), "prev_q", 2, "y"))

    # 필요한 보조 보고서 lazy fetch
    sources = {"cur": (cur_agg, cur_extras, cur_backlog, cur_data)}

    def _ensure_source(key):
        if key in sources:
            return sources[key]
        if key == "prev_q":
            d = fetch_business_sections_by_period(corp_code, str(cur_int - 1), quarter,
                                                   include_borrowings=False)
        elif key == "hist":
            d = fetch_business_sections_by_period(corp_code, str(cur_int - 2), "4Q",
                                                   include_borrowings=False)
        else:
            d = None
        if not d:
            sources[key] = (None, {}, None, None)
            return sources[key]
        agg = aggregate_sales_by_segment(d.get("sales_table", []), canonical_segments=canonical)
        extras = d.get("sales_extras") or {}
        backlog = (d.get("order_backlog") or {}).get("total")
        sources[key] = (agg, extras, backlog, d)
        return sources[key]

    # segment_series[canonical_seg] = [per period amount]
    segment_series = {seg: [] for seg in canonical}
    ratio_series = {seg: [] for seg in canonical}
    internal_series = []  # [per period 내부거래 amount]
    totals = []            # 부문 단순합 (비율 기준, 부문합=합계)
    consolidated = []      # 연결매출(내부거래 제거 후) — extras.totals, 조정 행 표시용
    order_backlog = {}
    periods_out = []

    for label, src_key, idx, kind in period_specs:
        src_agg, src_extras, src_backlog, _src_data = _ensure_source(src_key)
        periods_out.append({"label": label, "kind": kind})
        if src_agg is None:
            # 원천 보고서 fetch 실패 — 0.0이 아닌 None으로 기록 (데이터 미확보 기간).
            # 다운스트림(시트/서술문)은 truthiness 가드로 None 기간을 자연 스킵.
            for seg in canonical:
                segment_series[seg].append(None)
                ratio_series[seg].append(0.0)
            internal_series.append(None)
            totals.append(None)
            consolidated.append(None)
            continue
        # segment별 값 채우기
        seg_map = {s["segment"]: s for s in (src_agg or [])}
        for seg in canonical:
            row = seg_map.get(seg)
            if row and idx < len(row["amounts"]):
                segment_series[seg].append(row["amounts"][idx])
                ratio_series[seg].append(row["ratios"][idx] if idx < len(row["ratios"]) else 0.0)
            else:
                segment_series[seg].append(0.0)
                ratio_series[seg].append(0.0)
        # 내부거래
        internal = src_extras.get("internal") if src_extras else None
        internal_series.append(internal[idx] if internal and idx < len(internal) else 0.0)
        # 합계 = 부문 단순합으로 통일 (부문합=합계, 비율 합 100).
        # 연결매출(내부거래 제거 후)은 extras.totals를 consolidated에 별도 보관 → 시트5 "내부거래조정/연결" 행에 사용.
        seg_sum = sum(segment_series[s][-1] for s in canonical)
        totals.append(seg_sum)
        cons = None
        if src_extras:
            t = src_extras.get("totals")
            if t and idx < len(t) and t[idx]:
                # extras.totals가 seg_sum과 ±25% 이내면 연결매출로 신뢰
                if seg_sum > 0 and abs(t[idx] - seg_sum) / seg_sum < 0.25:
                    cons = t[idx]
        consolidated.append(cons)
        # (수주잔고는 별도 로직으로 처리 — 이 루프는 매출표만)

    segments_out = [
        {"segment": seg, "amounts": segment_series[seg], "ratios": ratio_series[seg]}
        for seg in canonical
    ]
    # 비율 재계산 (보조 보고서에서 온 기간은 원래 비율이 다른 기준일 수 있으므로)
    # totals[i]가 None(fetch 실패 기간)이면 falsy → 0.0
    for seg_row in segments_out:
        seg_row["ratios"] = [
            round((seg_row["amounts"][i] or 0.0) / totals[i] * 100, 1) if totals[i] else 0.0
            for i in range(len(totals))
        ]

    # ── 수주잔고: 4개 기간 구성 (당기 + 3개년 연말) ──
    # Q4 모드: [cur_Y, cur_Y-1, cur_Y-2, cur_Y-3] 4개 연말
    # Q1/Q2/Q3 모드: [cur_Q 말, cur_Y-1, cur_Y-2, cur_Y-3] 당기 분기말 + 3개년 연말
    backlog_periods = []  # [(label, year, quarter), ...]
    if quarter == "4Q":
        backlog_periods.append((_label_y(year), year, "4Q"))
    else:
        backlog_periods.append((_label_q(year, quarter), year, quarter))
    for y_off in [1, 2, 3]:
        y = str(cur_int - y_off)
        backlog_periods.append((_label_y(y), y, "4Q"))

    order_backlog_list = []  # [{"label": ..., "value": ...}, ...]
    for label, y, q in backlog_periods:
        # cur 보고서 재사용
        if y == year and q == quarter:
            bl = cur_backlog
        else:
            # 이미 fetch된 보조 보고서(sources 캐시) 재사용 — 재다운로드 방지
            reuse_key = None
            if y == str(cur_int - 1) and q == quarter:
                reuse_key = "prev_q"
            elif y == str(cur_int - 2) and q == "4Q":
                reuse_key = "hist"
            if reuse_key and reuse_key in sources:
                bl = sources[reuse_key][2]
            else:
                # 추가 fetch (수주잔고만 필요 → borrowings 스킵)
                bl_data = fetch_business_sections_by_period(corp_code, y, q,
                                                             include_borrowings=False)
                bl = (bl_data.get("order_backlog") or {}).get("total") if bl_data else None
        order_backlog_list.append({"label": label, "value": bl})

    return {
        "periods": periods_out,
        "segments": segments_out,
        "internal": internal_series,
        "totals": totals,
        "consolidated": consolidated,
        "order_backlog": order_backlog_list,
    }


def _parse_order_backlog_from_table(content):
    """수주상황 총괄표에서 자회사별 블록 단위로 '국내/해외 합계' 또는 '합계' 행의
    계약잔액을 합산한다 (연결 기준 총 계약잔액).

    구조 가정:
    - 다. 수주상황 섹션 내에 "1) 회사명", "2) 회사명", ... 형태로 자회사 블록이 순차 배치
    - 각 블록 끝에 [국내 합계 | 해외 합계 | 국내/해외 합계 | 합계] 행
    - 각 합계 행 뒤에 3개 숫자 (기본도급액, 완성공사액, 계약잔액)

    반환: int (백만원) 또는 None
    """
    clean = re.sub(r"<[^>]+>", "\n", content)
    lines = [l.strip() for l in clean.split("\n") if l.strip()]

    # 수주상황 섹션 범위 찾기
    # 1순위: "다./나./라. 수주상황" (현대건설, SK에코 등)
    # 2순위: "수주상황 총괄표"
    # 3순위: "다. 수주전략" / "수주 및 판매" (GS건설 등 — 전략 섹션에 표 포함)
    scope_start = -1
    for i, l in enumerate(lines):
        if re.match(r"^[가-힣]\.\s*수주상황", l) and "전략" not in l:
            scope_start = i
            break
    if scope_start < 0:
        for i, l in enumerate(lines):
            if "수주상황" in l and "총괄" in l:
                scope_start = i
                break
    if scope_start < 0:
        for i, l in enumerate(lines):
            if re.match(r"^[가-힣]\.\s*수주", l):
                scope_start = i
                break
    if scope_start < 0:
        return None
    scope_end = len(lines)
    for i in range(scope_start + 1, len(lines)):
        l = lines[i]
        if (re.match(r"^\d+\.\s", l) or
                re.match(r"^[가-힣]\.\s*(위험관리|파생|주요계약|연구개발|기타참고|영업에 관한 사항)", l) or
                "원재료 및 생산설비" in l):
            scope_end = i
            break

    # 자회사 블록 시작 마커:
    #   "N) 회사명" / "(N) 회사명" (N=아라비아 숫자)
    #   "(가) 회사명" / "가) 회사명" (한글 순서 문자)
    KOR_ORDER = "가나다라마바사아자차카타파하"
    block_marker_re = re.compile(
        rf"^\(?([\d]+|[{KOR_ORDER}])\)\s*\S+"
    )
    block_starts = [scope_start]
    for i in range(scope_start + 1, scope_end):
        l = lines[i]
        if (block_marker_re.match(l) and len(l) <= 35
                and "매출" not in l and "(단위" not in l):
            block_starts.append(i)
    block_starts.append(scope_end)

    def _parse_int(s):
        s = s.replace(",", "").replace(" ", "").strip()
        if re.match(r"^-?\d+$", s):
            try:
                return int(s)
            except ValueError:
                return None
        return None

    def _detect_unit_mult(seg_lines):
        """블록/스코프 내 '(단위: ...)' 선언 → 백만원 기준 승수. 미발견 시 None."""
        for l in seg_lines:
            cl = l.replace(" ", "")
            if "단위" not in cl:
                continue
            if "천원" in cl:
                return 0.001
            if "억원" in cl:
                return 100.0
            if "백만원" in cl or "백만" in cl:
                return 1.0
            # 순수 '원' 단위 (천원/백만원/억원의 일부가 아닌 경우)
            if re.search(r"(?<![천백억만])원", cl):
                return 1e-6
        return None

    # scope 전역 단위 (블록 자체 선언 없을 때 fallback)
    scope_unit = _detect_unit_mult(lines[scope_start:min(scope_start + 40, scope_end)])

    block_vals = []  # [(b_idx, 백만원 환산값), ...]
    for b_idx in range(len(block_starts) - 1):
        bs = block_starts[b_idx]
        be = block_starts[b_idx + 1]
        # 블록 내에서 우선순위 라벨: 국내/해외 합계 > 합계 > 총계
        # 끝에서부터 역방향으로 먼저 매칭되는 합계 우선
        best_val = None
        for i in range(be - 1, bs, -1):
            norm = lines[i].replace(" ", "").replace("·", "/").strip()
            if norm in ("국내/해외합계", "국내/해외계", "국내/해외총계",
                        "합계", "총계", "합  계", "총  계"):
                # 값 수집: 다음 5라인에서 3개 정수
                nums = []
                for j in range(i + 1, min(i + 10, be)):
                    v = _parse_int(lines[j])
                    if v is not None:
                        nums.append(v)
                        if len(nums) >= 3:
                            break
                    else:
                        if nums:
                            break
                if len(nums) >= 3:
                    best_val = nums[2]  # 계약잔액
                    break
        if best_val is not None:
            # 표 단위 감지 → 백만원으로 정규화 (천원/원 표기 회사 대응)
            mult = _detect_unit_mult(lines[bs:be])
            if mult is None:
                mult = scope_unit if scope_unit is not None else 1.0
            block_vals.append((b_idx, best_val * mult))

    if not block_vals:
        return None

    # intro 영역(첫 'N)' 마커 이전, b_idx=0) 이중 합산 방지:
    # 마커 블록이 존재하고 그 블록들에서도 합계가 잡혔다면, intro의 합계 행은
    # 자회사 블록들을 이미 합산한 연결 요약일 가능성이 높으므로 제외.
    has_marker_blocks = len(block_starts) > 2
    if has_marker_blocks and len(block_vals) >= 2 and block_vals[0][0] == 0:
        print("  [수주잔고] intro 영역(첫 마커 이전) 합계 행 제외 — 연결 요약 중복 합산 방지")
        block_vals = block_vals[1:]

    return int(round(sum(v for _, v in block_vals)))


def _parse_order_backlog(content):
    """
    수주잔고 추출. 여러 패턴 시도.
    반환: {"total": 백만원, "source": "..."} 또는 None
    """
    # 패턴 0 (최우선): 수주상황 총괄표에서 자회사별 '국내/해외 합계' 행의 계약잔액 합산
    total_from_table = _parse_order_backlog_from_table(content)
    if total_from_table is not None and total_from_table > 100_000:
        return {"total": total_from_table, "source": "수주상황 총괄표 합산"}

    # HTML 태그 제거 후 줄 단위 분할
    clean = re.sub(r"<[^>]+>", "\n", content)
    lines = [l.strip() for l in clean.split("\n") if l.strip()]

    # 패턴 1: "건설계약 수주잔고" 라인 다음 줄에 큰 숫자 (현대건설 등)
    for i, line in enumerate(lines):
        if "건설계약 수주잔고" in line or line.strip() == "수주잔고":
            for j in range(i + 1, min(i + 5, len(lines))):
                cell = lines[j].replace(",", "").strip()
                if re.match(r"^\d{6,}$", cell):
                    val = int(cell)
                    if val > 100_000:
                        return {"total": val, "source": "건설계약 수주잔고"}

    # 패턴 2a: 본문 텍스트 "계약잔액은 X조 Y억원" (대우건설 등)
    for line in lines:
        m = re.search(r"계약\s*잔액은?\s*(\d+)조\s*(\d{1,3}(?:,\d{3})*)?\s*억", line)
        if m:
            try:
                jo = int(m.group(1))
                eok = int(m.group(2).replace(",", "")) if m.group(2) else 0
                # 백만원 단위로 변환: 1조 = 1,000,000 백만원, 1억 = 100 백만원
                total = jo * 1_000_000 + eok * 100
                return {"total": total, "source": "본문 텍스트"}
            except (ValueError, AttributeError):
                pass

    # 패턴 2b: "연결기준 계약잔액은 X백만원" (현대건설 등) — 내부거래 제외 금액 우선
    best_mwon = None
    for line in lines:
        # "내부거래로 인한 계약잔액 XXX백만원을 제외한 연결기준 계약잔액은 YYY백만원"
        m = re.search(
            r"(?:내부거래[^.]*?제외한[^.]*?)?(?:연결기준)?\s*계약\s*잔액은?\s*([\d,]+)\s*백만원",
            line)
        if m:
            try:
                val = int(m.group(1).replace(",", ""))
                if val > 100_000:
                    best_mwon = val  # 마지막 매칭(내부거래 제외 후)을 최종으로
            except ValueError:
                pass
    if best_mwon is not None:
        return {"total": best_mwon, "source": "연결기준 계약잔액(백만원)"}

    # 패턴 3: "수주상황(요약)" / "수주현황(요약)" 표 합계 행 (대우건설, HDC)
    for kw in ["수주상황(요약)", "수주현황(요약)", "수주상황 (요약)", "수주현황 (요약)"]:
        pos = content.find(kw)
        if pos < 0:
            continue
        section = content[pos:pos + 5000]
        # <TR> 단위 파싱하여 "합계" 행의 마지막 숫자
        trs = re.findall(r"<TR[^>]*>(.*?)</TR>", section, re.DOTALL | re.IGNORECASE)
        for tr in trs:
            cells_raw = re.findall(r"<(?:TD|TH)[^>]*>(.*?)</(?:TD|TH)>", tr, re.DOTALL | re.IGNORECASE)
            cells = []
            for c in cells_raw:
                c = re.sub(r"<[^>]+>", "", c).replace("&nbsp;", " ").strip()
                cells.append(c)
            if not cells:
                continue
            if cells[0] in ("합계", "합 계", "총계", "합  계"):
                # 마지막 숫자 셀 = 계약잔액
                for c in reversed(cells):
                    cv = c.replace(",", "").replace(" ", "")
                    if re.match(r"^\d{6,}$", cv):
                        try:
                            return {"total": int(cv), "source": f"{kw} 합계"}
                        except ValueError:
                            pass

    return None


def fetch_business_sections(corp_code, year="2025", include_borrowings=False,
                              include_contingencies=False):
    """
    사업보고서에서 '사업의 내용' 관련 섹션 추출.
    반환: {
        'overview_lines': 사업부문별 개요 텍스트 라인,
        'sales_table': 매출실적 구조화 데이터,
        'sales_text': 매출/수주상황 본문 텍스트 라인,
        'products_text': 주요 제품 텍스트,
        'materials_text': 원재료 및 생산설비 텍스트,
        'order_backlog': 수주잔고 (백만원),
    }
    """
    return _fetch_business_sections_inner(
        _fetch_business_report_rcept(corp_code, year),
        include_borrowings=include_borrowings,
        include_contingencies=include_contingencies)


def fetch_business_sections_by_period(corp_code, year, quarter,
                                        include_borrowings=True,
                                        include_contingencies=False):
    """연도+분기 기준 정기보고서 조회 (4Q=사업보고서, 2Q=반기보고서, 1Q/3Q=분기보고서)."""
    return _fetch_business_sections_inner(
        _fetch_periodic_report_rcept(corp_code, year, quarter),
        include_borrowings=include_borrowings,
        include_contingencies=include_contingencies)


def _fetch_business_sections_inner(rcept_no, include_borrowings=True,
                                     include_contingencies=False):
    """공통 내부 파싱 함수 — rcept_no 기반.
    include_borrowings=False: borrowings_bonds 파싱(LLM 호출) 스킵 (성능 최적화).
    include_contingencies=True: 시트7 PF 우발부채 raw 텍스트 추출 (LLM 호출은 외부에서)."""
    if not rcept_no:
        return None
    content = _download_report_html(rcept_no)
    if not content:
        return None

    result = {
        "rcept_no": rcept_no,
        "overview_lines": [],
        "sales_table": [],
        "sales_text": [],
        "products_text": [],
        "materials_text": [],
        "order_backlog": None,
        "top_orders": [],
    }

    # 수주잔고 + 주요 프로젝트
    result["order_backlog"] = _parse_order_backlog(content)
    result["top_orders"] = parse_top_orders(content, top_n=5)

    # 1) 사업의 개요 + 주요 제품 및 서비스
    # "사업의 개요" 섹션부터 (사업부문별 사업 내용 텍스트가 풍부)
    pos_overview = -1
    for kw in ["사업의 개요", "1. 사업의 개요", "사업개요"]:
        # 본문 시작 위치 찾기 (목차 제외 → 두 번째 매칭 우선)
        positions = [m.start() for m in re.finditer(re.escape(kw), content)]
        if len(positions) >= 2:
            pos_overview = positions[1]
            break
        elif positions:
            pos_overview = positions[0]
            break

    def _truncation_marker(total_chars, kept_chars):
        return f"[※ 이하 원문 생략 — 전체 {total_chars}자 중 {kept_chars}자만 포함]"

    if pos_overview > 0:
        # 매출 및 수주상황 직전까지
        sales_positions = [m.start() for m in re.finditer("매출 및 수주상황", content[pos_overview:])]
        overview_truncated = False
        if len(sales_positions) >= 1:
            end_pos = pos_overview + sales_positions[0]
        else:
            end_pos = pos_overview + 30000
            overview_truncated = len(content) > end_pos
        lines = _section_text(content, pos_overview, end_pos)
        # 50자 이상의 의미있는 사업 설명
        result["overview_lines"] = [l for l in lines if 50 <= len(l) <= 600]
        result["products_text"] = [l for l in lines if 5 <= len(l) <= 200]
        if overview_truncated:
            marker = _truncation_marker(len(content) - pos_overview, end_pos - pos_overview)
            result["overview_lines"].append(marker)
            result["products_text"].append(marker)

    # 2) 매출 및 수주상황 (본문)
    # 두 번째 매칭이 본문 (첫 번째는 목차) — 매칭 2개 이상이면 두 번째, 아니면 마지막(=유일)
    sales_positions = [m.start() for m in re.finditer("매출 및 수주상황", content)]
    if sales_positions:
        if len(sales_positions) >= 2:
            pos_sales = sales_positions[1]
        else:
            pos_sales = sales_positions[-1]
        # 다음 섹션 직전까지
        sales_truncated = False
        pos_next = content.find("원재료 및 생산설비", pos_sales)
        if pos_next < 0:
            pos_next = content.find("위험관리", pos_sales)
        if pos_next < 0:
            pos_next = pos_sales + 50000
            sales_truncated = len(content) > pos_next
        lines = _section_text(content, pos_sales, pos_next)
        result["sales_text"] = lines
        # 매출실적 표 파싱 (단위 정규화 포함 → 백만원)
        result["sales_table"] = _parse_sales_table(lines)
        # 내부거래/합계 행 파싱 (동일 단위 정규화 적용)
        extras = _parse_sales_extras(lines)
        unit_mult = _detect_sales_unit_multiplier(lines)
        if unit_mult != 1.0 and extras:
            for k in ("internal", "totals", "subtotals"):
                if extras.get(k):
                    extras[k] = [v * unit_mult for v in extras[k]]
        result["sales_extras"] = extras
        if sales_truncated:
            result["sales_text"].append(
                _truncation_marker(len(content) - pos_sales, pos_next - pos_sales))

    # 3) 원재료 및 생산설비
    # 본문 위치 찾기: "원재료 및 생산설비</TITLE>" 우선 (본문 마커), 없으면 마지막 매칭
    mat_positions = [m.start() for m in re.finditer("원재료 및 생산설비", content)]
    pos_mat = -1
    for p in mat_positions:
        if content[p:p+50].find("</TITLE>") >= 0:
            pos_mat = p
            break
    if pos_mat < 0 and mat_positions:
        pos_mat = mat_positions[-1]
    if pos_mat > 0:
        # 다음 섹션 직전까지
        pos_next = -1
        for kw in ["재무에 관한 사항", "위험관리", "파생거래", "주요계약 및 연구개발"]:
            p = content.find(kw, pos_mat + 50)
            if p > 0 and (pos_next < 0 or p < pos_next):
                pos_next = p
        mat_truncated = False
        if pos_next < 0:
            pos_next = pos_mat + 30000
            mat_truncated = len(content) > pos_next
        lines = _section_text(content, pos_mat, pos_next)
        result["materials_text"] = lines
        # 원자재 가격변동 추이 구조화 파싱
        result["raw_material_prices"] = _parse_raw_material_prices(lines)
        if mat_truncated:
            result["materials_text"].append(
                _truncation_marker(len(content) - pos_mat, pos_next - pos_mat))

    # 4) 차입금 및 사채 주석 — LLM hybrid 우선, 정규 파서 fallback
    if not include_borrowings:
        result["borrowings_bonds"] = None
        return result
    bb_llm = None
    bond_section_meta = None  # 사채 섹션 메타 (잔액 0 → bonds=None 케이스 안내용)
    try:
        raw_sections = extract_borrowings_raw_sections(content)
        if raw_sections:
            # 사채 키워드 title 섹션 메타 추출 (LLM 결과와 무관, 메타만 보존)
            for s in raw_sections:
                if "사채" in s.get("title", ""):
                    body_size = sum(len(l) for l in s.get("lines", []))
                    if body_size > 100:
                        bond_section_meta = {
                            "title": s["title"],
                            "size": body_size,
                        }
                    break
            # LLM 파서는 시공사분석_보고서.parse_borrowings_bonds_via_llm에서 호출
            # 순환 import 회피 위해 lazy import
            try:
                import importlib
                import sys as _sys
                if "시공사분석_보고서" not in _sys.modules:
                    # __main__으로 이미 실행 중인 동일 파일이면 재-exec 하지 않고 재사용
                    _target = os.path.abspath(
                        os.path.join(os.path.dirname(__file__), "시공사분석_보고서.py"))
                    _main_mod = _sys.modules.get("__main__")
                    _main_file = getattr(_main_mod, "__file__", None) if _main_mod else None
                    if _main_file and os.path.abspath(_main_file) == _target:
                        _sys.modules["시공사분석_보고서"] = _main_mod
                    else:
                        import importlib.util
                        _spec = importlib.util.spec_from_file_location(
                            "시공사분석_보고서", _target)
                        if _spec:
                            _mod = importlib.util.module_from_spec(_spec)
                            # 무거운 main 코드는 __name__ == "__main__"에서만 실행됨 → safe
                            _spec.loader.exec_module(_mod)
                            _sys.modules["시공사분석_보고서"] = _mod
                report_mod = _sys.modules.get("시공사분석_보고서")
                if report_mod and hasattr(report_mod, "parse_borrowings_bonds_via_llm"):
                    bb_llm = report_mod.parse_borrowings_bonds_via_llm(
                        raw_sections, rcept_no=rcept_no)
            except Exception as e:
                print(f"  [LLM 차입금] 호출 실패: {e}")
                bb_llm = None
    except Exception as e:
        print(f"  [LLM 차입금] raw 추출 실패: {e}")
        bb_llm = None

    if bb_llm:
        result["borrowings_bonds"] = bb_llm
        result["borrowings_bonds_source"] = "llm"
    else:
        # Fallback: 기존 정규 파서
        try:
            bb_regex = parse_borrowings_bonds(content)
            if bb_regex:
                result["borrowings_bonds"] = bb_regex
                result["borrowings_bonds_source"] = "regex"
            else:
                result["borrowings_bonds"] = None
        except Exception:
            result["borrowings_bonds"] = None
    # raw 사채 섹션 메타 보존 (시트6 출력 시 bonds 빈 케이스 안내용)
    result["borrowings_raw_meta"] = {"bond_section": bond_section_meta}

    # 5) PF 우발부채 raw 추출 (시트7) — LLM 호출은 외부에서
    if include_contingencies:
        try:
            result["contingencies_raw"] = extract_contingencies_raw_sections(content)
        except Exception as e:
            print(f"  [PF우발 raw] 추출 실패: {e}")
            result["contingencies_raw"] = None
    else:
        result["contingencies_raw"] = None

    return result


def _parse_raw_material_prices(lines):
    """
    '주요 원재료 가격변동 추이' 표를 구조화 파싱 (회사별 구조 차이 대응).

    지원 구조:
    1) 현대건설식: 순번 | 자재명 | 당기 | 전기 | 전전기 | 단위/비고
    2) HDC식: 사업부문 | 자재명 | (단위) | 당기 | 전기 | 전전기
    3) 대우건설식: 자재명 | "91,400원/㎥" (단위 포함 값)
    4) 삼성물산식: 부문 | 품목 | 단위 | 제N기 | 제N-1기 | 제N-2기

    공통 전략: 주요 자재 키워드(철근/레미콘/시멘트/후판/강판/봉강/골재/콘크리트파일)
    발견 시 이후 10라인에서 3개 숫자값을 수집, 단위가 값에 붙어 있으면 분리.

    반환: [{"자재", "원재료명", "당기", "전기", "전전기", "단위",
             "전기대비", "전전기대비"}, ...]
    """
    # '가격변동' 섹션 범위 찾기 (표제 관대하게)
    start = -1
    end = len(lines)
    for i, l in enumerate(lines):
        if ("가격변동" in l or "가격 변동" in l) and "추이" in l:
            start = i + 1
            break
    if start < 0:
        # 폴백: "원재료" 키워드 직후부터
        for i, l in enumerate(lines):
            if "원재료" in l and i < 5:
                start = i + 1
                break
    if start < 0:
        return []

    # 종료 마커
    for i in range(start, len(lines)):
        l = lines[i]
        if (i > start + 3 and
            ("주요 설비" in l or "설비의 현황" in l or l.startswith("나.")
             or l.startswith("다.") or "매입처" in l and "합계" in lines[max(0,i-3):i][-1:] + [""])):
            end = i
            break

    section = lines[start:end]
    if len(section) < 4:
        return []

    MATERIAL_KEYWORDS = {
        "철근": "철근",
        "봉강": "철근",
        "레미콘": "레미콘",
        "시멘트": "시멘트",
        "후판": "후판",
        "강판": "후판",
        "골재": "골재",
        "콘크리트파일": "콘크리트파일",
    }

    UNIT_IN_VALUE_RE = re.compile(r"^([\d,]+(?:\.\d+)?)\s*(원?/?[^\d\s]*)$")

    def _extract_num_and_unit(s):
        """'91,400원/㎥' → (91400.0, '원/㎥'), '91,400' → (91400.0, ''), 숫자 아님 → (None, '').
        연도/기간 헤더(2025년 말, 제62기 등)는 거부."""
        s = s.strip()
        if not s:
            return None, ""
        # 연도/기간 헤더 거부
        if re.search(r"(년\s*말|년\s*도|년도|월|제\s*\d+\s*기|기말|분기)", s):
            return None, ""
        # 순수 숫자
        pure = s.replace(",", "").replace(" ", "")
        try:
            v = float(pure)
            # 연도 범위(1990~2100)는 헤더로 간주해 거부
            if 1990 <= v <= 2100 and "." not in pure:
                return None, ""
            return v, ""
        except ValueError:
            pass
        # 단위 포함 "91,400원/㎥"
        m = UNIT_IN_VALUE_RE.match(s.replace(" ", ""))
        if m:
            unit = m.group(2)
            # 단위에 시간/기간 표현이 있으면 값 거부
            if re.search(r"(년|월|일|기|분기)", unit):
                return None, ""
            try:
                return float(m.group(1).replace(",", "")), unit
            except ValueError:
                return None, ""
        return None, ""

    # 서술 문장 차단용 (테이블 셀이 아님)
    SENTENCE_END = ("하였습니다", "습니다", "이며", "으며", "이다", "유지", "감소", "상승", "입니다")

    def _is_material_line(s):
        """테이블 셀 형태의 자재명 라인인지.
        - 공백 제거 후 길이 ≤25 (서술 문장 제외)
        - 숫자는 괄호 속 스펙(예: HD 10MM, 25-24-150)만 허용 → 괄호 제거 후 숫자 없어야 함
        - 문장 종결 표현 포함 시 제외
        - 주요 자재 키워드 정확히 1개 포함 (다중 나열 설명 제외)
        """
        clean = s.replace(" ", "").strip()
        if not clean or len(clean) > 25:
            return None
        # 괄호 내 제거 후 숫자/특수문자 있으면 제외
        no_paren = re.sub(r"\([^)]*\)", "", clean)
        if any(c.isdigit() for c in no_paren.replace(",", "")):
            return None
        if any(end in clean for end in SENTENCE_END):
            return None
        matched = set(canonical for kw, canonical in MATERIAL_KEYWORDS.items() if kw in clean)
        if len(matched) != 1:
            return None  # 0개(미매칭) 또는 2개+ 다른 canonical(설명 문장) 둘 다 제외
        return next(iter(matched))

    results = []
    used_lines = set()
    seen_materials = set()

    for i, line in enumerate(section):
        if i in used_lines:
            continue
        canonical = _is_material_line(line)
        if not canonical or canonical in seen_materials:
            continue
        # 이후 15라인에서 숫자값 3개 수집 (단위 감지)
        nums = []
        units = []
        look_end = min(len(section), i + 16)
        for j in range(i + 1, look_end):
            if j in used_lines:
                continue
            # 다른 자재 키워드 만나면 중단
            if _is_material_line(section[j]):
                break
            n, u = _extract_num_and_unit(section[j])
            if n is None:
                # 첫 숫자 만나기 전 비숫자는 허용 (단위/비고 등), 중간에 나오면 중단
                if nums:
                    continue  # 혹시 설명 라인
                continue
            # 숫자 필터: 5 이상 (백만원 단위 매입액은 수억~수천억이라 섞일 수 있음)
            # 매입액(매우 큼) vs 단가(상대적으로 작음) 구별: 최초 수집된 값과 10배 이상 차이나면 배제
            if nums and (n > nums[0] * 10 or n < nums[0] * 0.1):
                break
            nums.append(n)
            if u:
                units.append(u)
            used_lines.add(j)
            if len(nums) >= 3:
                break
        if len(nums) < 2:
            continue
        cur = nums[0]
        prev = nums[1]
        prev2 = nums[2] if len(nums) >= 3 else None

        def _pct(a, b):
            if a is None or b is None or b == 0:
                return None
            return (a - b) / b

        unit_str = units[0] if units else ""
        # 단위 라인이 자재명 앞에 있는 경우 (HDC: 사업부문 | 자재명 | (ton당))
        # 폴백: section에서 근처 "(ton당)" 같은 패턴 찾기
        if not unit_str:
            for j in range(max(0, i - 3), min(len(section), i + 5)):
                s = section[j].strip()
                if ("원/" in s or "ton당" in s or "톤당" in s or "㎥" in s
                        or "루베" in s or "BULK" in s) and not any(c.isdigit() for c in s.replace(",", "")):
                    unit_str = s.strip("()")
                    break

        results.append({
            "자재": canonical,
            "원재료명": line.strip(),
            "당기": cur,
            "전기": prev,
            "전전기": prev2,
            "단위": unit_str,
            "전기대비": _pct(cur, prev),
            "전전기대비": _pct(cur, prev2),
        })
        seen_materials.add(canonical)
    return results


def summarize_sales(sales_table):
    """
    매출실적 표를 요약: 사업부문별 비중, 국내/해외 비중, 가장 큰 부문
    + 전년 대비 변화 분석 (사업부문별, 가장 큰 변화 부문)
    """
    if not sales_table:
        return None
    # 당기/전기 기준 합계
    total_cur = sum(row["amounts"][0] for row in sales_table if row["amounts"])
    total_prev = sum(row["amounts"][1] for row in sales_table if row["amounts"] and len(row["amounts"]) >= 2)
    if total_cur == 0:
        return None

    # 사업부문별 합계 (국내+해외, 당기/전기)
    segment_totals = {}      # {seg: 당기 합계}
    segment_prev = {}         # {seg: 전기 합계}
    segment_region = {}       # {seg: {"국내": 당기, "해외": 당기}}
    for row in sales_table:
        seg = row["segment"]
        cur_amt = row["amounts"][0] if row["amounts"] else 0
        prev_amt = row["amounts"][1] if row["amounts"] and len(row["amounts"]) >= 2 else 0
        region = row["region"]
        segment_totals[seg] = segment_totals.get(seg, 0) + cur_amt
        segment_prev[seg] = segment_prev.get(seg, 0) + prev_amt
        if seg not in segment_region:
            segment_region[seg] = {}
        segment_region[seg][region] = segment_region[seg].get(region, 0) + cur_amt

    # 국내/해외 비중 (당기/전기)
    domestic = sum(row["amounts"][0] for row in sales_table
                   if row["region"] in ("국내", "내수") and row["amounts"])
    overseas = sum(row["amounts"][0] for row in sales_table
                   if row["region"] in ("해외", "수출") and row["amounts"])
    domestic_prev = sum(row["amounts"][1] for row in sales_table
                        if row["region"] in ("국내", "내수") and row["amounts"] and len(row["amounts"]) >= 2)
    overseas_prev = sum(row["amounts"][1] for row in sales_table
                        if row["region"] in ("해외", "수출") and row["amounts"] and len(row["amounts"]) >= 2)

    # 사업부문별 정렬 (당기 기준)
    sorted_segments = sorted(segment_totals.items(), key=lambda x: -x[1])

    # 전년 대비 가장 큰 변화 (절대값 기준) 부문
    segment_changes = []
    for seg, cur in segment_totals.items():
        prev = segment_prev.get(seg, 0)
        diff = cur - prev
        pct = (diff / abs(prev) * 100) if prev else 0
        segment_changes.append({
            "segment": seg,
            "cur": cur,
            "prev": prev,
            "diff": diff,
            "pct": pct,
        })
    # 절대값 변화 큰 순
    sorted_changes = sorted(segment_changes, key=lambda x: -abs(x["diff"]))

    return {
        "total": total_cur,
        "total_prev": total_prev,
        "segments": sorted_segments,  # [(segment, amount), ...] 당기 기준
        "segment_changes": sorted_changes,  # 변화 큰 순
        "segment_region": segment_region,
        "domestic": domestic,
        "overseas": overseas,
        "domestic_prev": domestic_prev,
        "overseas_prev": overseas_prev,
        "domestic_pct": domestic / total_cur * 100 if total_cur else 0,
        "overseas_pct": overseas / total_cur * 100 if total_cur else 0,
    }


def parse_top_orders(content, top_n=5):
    """
    수주 상세 표에서 계약잔액 큰 순으로 N개 프로젝트 추출.
    회사별 키워드 차이 대응: '다. 수주상황', '수주상황(상세)', '수주현황(상세)' 등
    표 구조 차이 대응: <TR> 단위 행 파싱.
    반환: [{"name": 공사명, "balance": 계약잔액(백만원)}, ...]
    """
    # 1) 수주 상세 섹션 진입점 찾기
    candidates = []
    for kw in ["수주상황(상세)", "수주현황(상세)", "다. 수주상황", "라. 수주상황",
               "수주상황", "수주현황"]:
        for m in re.finditer(re.escape(kw), content):
            candidates.append((m.start(), kw))
    if not candidates:
        return []
    # 본문 우선: 가장 뒤 위치 (앞쪽은 보통 "참조" 안내문)
    candidates.sort(key=lambda x: -x[0])

    # 헤더/합계/카테고리 키워드 (제외)
    HEADER_KEYS = {
        "국내", "해외", "구분", "공사명", "발주처", "기본도급액", "완성공사액",
        "계약잔액", "품목", "구 분", "기 본도급액", "완 성공사액", "계 약잔액",
        "관급공사", "민간공사", "도급공사", "분양공사", "기타", "소계",
        "합계", "총계", "합 계", "총 계", "소 계",
    }
    # 합계/카테고리 패턴 (포함되어 있으면 제외)
    EXCLUDE_PATTERNS = [
        r"^합\s*계$", r"^소\s*계$", r"^총\s*계$",
        r"합계$", r"소계$", r"총계$",
        r"^국내\s*합계$", r"^해외\s*합계$", r"국내\s*/\s*해외",
        r"^기타\s*\(", r"^분양공사", r"^도급공사", r"^관급공사", r"^민간공사",
    ]
    EXCLUDE_REGEX = [re.compile(p) for p in EXCLUDE_PATTERNS]

    for entry_pos, _kw in candidates[:3]:
        section = content[entry_pos:entry_pos + 200000]
        # 다음 큰 섹션 진입 시 종료
        end_kw_pos = []
        for end_kw in ["5. 위험관리", "6. 주요계약", "위험관리 및 파생거래", "라. 수주상황 (요약)"]:
            ep = section.find(end_kw, 100)
            if ep > 0:
                end_kw_pos.append(ep)
        if end_kw_pos:
            section = section[:min(end_kw_pos)]

        # <TR> 행 단위 파싱
        trs = re.findall(r"<TR[^>]*>(.*?)</TR>", section, re.DOTALL | re.IGNORECASE)
        projects = []
        for tr in trs:
            # td/th 셀 추출
            cells_raw = re.findall(r"<(?:TD|TH)[^>]*>(.*?)</(?:TD|TH)>", tr, re.DOTALL | re.IGNORECASE)
            cells = []
            for c in cells_raw:
                c = re.sub(r"<[^>]+>", "", c)
                c = c.replace("&nbsp;", " ").replace("\xa0", " ").strip()
                cells.append(c)
            if len(cells) < 4:
                continue

            # 텍스트 셀(공사명/발주처) + 숫자 셀(금액)
            # 날짜 형식 ("2023-12-15", "2023년 12월", "2023.12") 제외
            text_cells = []
            for c in cells:
                if not c or len(c) < 3:
                    continue
                # 숫자만으로 구성
                if re.match(r"^[\d,.\s\-]+$", c):
                    continue
                # 날짜 형식
                if re.match(r"^\d{4}[-./년\s]", c):
                    continue
                if re.match(r"^\d{4}\s*년\s*\d{1,2}", c):
                    continue
                text_cells.append(c)

            num_cells = []       # [(값, 연도의심 여부), ...]
            for c in cells:
                cv = c.replace(",", "").replace(" ", "")
                if re.match(r"^\d{4,}$", cv):
                    try:
                        v = int(cv)
                    except ValueError:
                        continue
                    # 콤마 없는 순수 4자리 연도 범위(준공예정 '2027' 등) 표시
                    year_like = bool(re.fullmatch(r"(19|20)\d{2}", c.replace(" ", ""))
                                     and 1990 <= v <= 2100)
                    num_cells.append((v, year_like))

            # 헤더/합계/카테고리 행 제외
            if any(c in HEADER_KEYS for c in text_cells):
                continue
            if any(any(rgx.match(c) for rgx in EXCLUDE_REGEX) for c in text_cells):
                continue
            # 공사명 후보: 5~80자, 합계/소계 키워드 미포함
            name_candidates = [c for c in text_cells
                               if 5 <= len(c) <= 80
                               and not any(kw in c for kw in ("합계", "소계", "총계", "(국내)", "(해외)"))]
            if not name_candidates:
                continue
            # 숫자 셀이 최소 3개 (도급액, 완성액, 잔액)
            if len(num_cells) < 3:
                continue
            # 마지막 숫자 = 계약잔액 — 단, 행에 5자리 이상 금액이 존재하면
            # 순수 4자리 연도(준공예정 '2027' 등)는 잔액 후보에서 제외
            if any(v >= 10000 for v, yl in num_cells if not yl):
                non_year = [v for v, yl in num_cells if not yl]
                balance = non_year[-1]
            else:
                balance = num_cells[-1][0]
            if balance < 10000:  # 100억원 미만 제외 (백만원 단위)
                continue

            # 발주처 키워드 (포함되면 발주처 가능성 높음 → 후순위)
            CLIENT_KW = ("주식회사", "(주)", "(주식회사)", "조합", "공단", "재단",
                         "법인", "본부", "센터", "청", "도청", "시청", "구청", "군청",
                         "Co.,", "CO.,", "Ltd", "LTD", "INC", "S.A", "B.V")
            # 공사 키워드 (공사명일 가능성 높음)
            PROJECT_KW = ("아이파크", "사업", "공사", "프로젝트", "단지", "타워",
                          "재개발", "재건축", "정비", "신축", "복합", "Project",
                          "PKG", "건설", "현장", "설치", "증설", "Phase")

            non_client = [c for c in name_candidates
                          if not any(kw in c for kw in CLIENT_KW)]
            with_project_kw = [c for c in non_client
                               if any(kw in c for kw in PROJECT_KW)]
            # 우선순위: 공사 키워드 + 발주처 키워드 없음 → 발주처 키워드 없음 → 가장 긴 것
            if with_project_kw:
                name = with_project_kw[0]
            elif non_client:
                name = non_client[0]
            else:
                name = name_candidates[0]

            projects.append({
                "name": name,
                "balance": balance,
            })

        if len(projects) >= 3:
            projects.sort(key=lambda x: -x["balance"])
            return projects[:top_n]

    return []


def analyze_order_changes(top_orders_cur, top_orders_prev):
    """
    당기/전기 수주 상세 비교 분석.
    top_orders_cur/prev: [{"name": 공사명, "balance": 계약잔액(백만원)}, ...]
    반환: {
        "new_projects": 신규 등장 프로젝트 (전기에 없던 것),
        "removed_projects": 소멸 프로젝트 (당기에 없는 것),
        "increased": 잔액 증가 프로젝트 (매칭된 것 중),
        "decreased": 잔액 감소 프로젝트,
        "top_by_balance": 잔액 큰 순 (당기),
    }
    """
    if not top_orders_cur:
        return None

    result = {
        "new_projects": [],
        "removed_projects": [],
        "increased": [],
        "decreased": [],
        "top_by_balance": sorted(top_orders_cur, key=lambda x: -x["balance"]),
    }

    if not top_orders_prev:
        # 전기 데이터 없으면 당기 데이터만 반환
        result["new_projects"] = top_orders_cur
        return result

    # 프로젝트명 유사도 매칭 (이름이 정확히 같지 않을 수 있음)
    def _name_similarity(a, b):
        """두 프로젝트명의 유사도 (0~1). 공통 키워드 비율 기반."""
        # 짧은 토큰 제거 후 비교
        tokens_a = set(re.split(r'[\s·,/()]+', a))
        tokens_b = set(re.split(r'[\s·,/()]+', b))
        tokens_a = {t for t in tokens_a if len(t) >= 2}
        tokens_b = {t for t in tokens_b if len(t) >= 2}
        if not tokens_a or not tokens_b:
            return 0
        common = tokens_a & tokens_b
        return len(common) / min(len(tokens_a), len(tokens_b))

    # 당기 → 전기 매칭
    matched_cur = set()
    matched_prev = set()
    matches = []  # (cur_idx, prev_idx, similarity)

    for ci, cur in enumerate(top_orders_cur):
        best_sim = 0
        best_pi = -1
        for pi, prev in enumerate(top_orders_prev):
            sim = _name_similarity(cur["name"], prev["name"])
            if sim > best_sim:
                best_sim = sim
                best_pi = pi
        if best_sim >= 0.5 and best_pi >= 0:
            matches.append((ci, best_pi, best_sim))

    # 중복 매칭 해소 (similarity 높은 것 우선)
    matches.sort(key=lambda x: -x[2])
    for ci, pi, sim in matches:
        if ci in matched_cur or pi in matched_prev:
            continue
        matched_cur.add(ci)
        matched_prev.add(pi)
        cur = top_orders_cur[ci]
        prev = top_orders_prev[pi]
        diff = cur["balance"] - prev["balance"]
        pct = (diff / abs(prev["balance"]) * 100) if prev["balance"] else 0
        entry = {
            "name": cur["name"],
            "balance_cur": cur["balance"],
            "balance_prev": prev["balance"],
            "diff": diff,
            "pct": pct,
        }
        if diff > 0:
            result["increased"].append(entry)
        elif diff < 0:
            result["decreased"].append(entry)

    # 신규 프로젝트 (당기에만 존재)
    for ci, cur in enumerate(top_orders_cur):
        if ci not in matched_cur:
            result["new_projects"].append(cur)

    # 소멸 프로젝트 (전기에만 존재)
    for pi, prev in enumerate(top_orders_prev):
        if pi not in matched_prev:
            result["removed_projects"].append(prev)

    # 정렬: 변화 절대값 큰 순
    result["increased"].sort(key=lambda x: -abs(x["diff"]))
    result["decreased"].sort(key=lambda x: -abs(x["diff"]))
    result["new_projects"].sort(key=lambda x: -x["balance"])
    result["removed_projects"].sort(key=lambda x: -x["balance"])

    return result


if __name__ == "__main__":
    # 테스트
    import sys
    sys.stdout.reconfigure(encoding="utf-8")
    import xml.etree.ElementTree as ET
    cache = os.path.join(SCRIPT_DIR, "corpcode_cache.xml")
    tree = ET.parse(cache)
    name_to_code = {}
    for item in tree.getroot().findall("list"):
        n = item.findtext("corp_name", "")
        c = item.findtext("corp_code", "")
        s = item.findtext("stock_code", "").strip()
        if s and c:
            name_to_code[n] = c

    company = sys.argv[1] if len(sys.argv) > 1 else "현대건설"
    cc = name_to_code.get(company)
    if not cc:
        print(f"corp_code 없음: {company}")
        sys.exit(1)
    print(f"{company} (corp_code={cc})")
    sections = fetch_business_sections(cc, "2025")
    if not sections:
        print("추출 실패")
        sys.exit(1)
    print(f"\n접수번호: {sections['rcept_no']}")
    print(f"개요 라인: {len(sections['overview_lines'])}개")
    print(f"매출/수주 텍스트: {len(sections['sales_text'])}개")
    print(f"매출실적 표: {len(sections['sales_table'])}개 행")
    print(f"원재료 텍스트: {len(sections['materials_text'])}개")

    if sections["sales_table"]:
        print("\n=== 매출실적 (당기) ===")
        for row in sections["sales_table"]:
            amts = row["amounts"]
            ratios = row["ratios"]
            print(f"  {row['segment']:10s} {row['region']:4s}: "
                  f"{amts[0]:>15,.0f} ({ratios[0]:>5.1f}%) | "
                  f"{amts[1]:>15,.0f} ({ratios[1]:>5.1f}%)")

    summary = summarize_sales(sections["sales_table"])
    if summary:
        print(f"\n=== 요약 ===")
        print(f"  총 매출: {summary['total']:,.0f}")
        print(f"  국내: {summary['domestic']:,.0f} ({summary['domestic_pct']:.1f}%)")
        print(f"  해외: {summary['overseas']:,.0f} ({summary['overseas_pct']:.1f}%)")
        print(f"  사업부문별:")
        for seg, amt in summary["segments"]:
            pct = amt / summary["total"] * 100
            print(f"    {seg:10s} {amt:>15,.0f} ({pct:.1f}%)")


# ──────────────────────────────────────────────
# 차입금 및 사채 주석 파싱
# ──────────────────────────────────────────────

def _find_footnote_sections(content):
    """DART 보고서 content에서 차입금/사채 관련 주석 섹션 위치+텍스트 추출.
    TITLE 태그 우선, P 태그 fallback.
    연결재무제표 주석 우선 (별도 제외).
    반환: [{"type": "차입금"|"사채"|"차입금_사채", "lines": [str], "scope": "연결"|"별도"}]
    """
    title_pat = re.compile(r"<TITLE[^>]*>(.*?)</TITLE>", re.IGNORECASE | re.DOTALL)
    all_titles = list(title_pat.finditer(content))

    results = []

    for i, m in enumerate(all_titles):
        t_text = re.sub(r"<[^>]+>", "", m.group(1)).strip()
        # 연결 vs 별도 판별
        scope = "연결" if "연결" in t_text else "별도"
        # 별도 재무제표 주석은 스킵 (연결만)
        if scope == "별도":
            continue

        # 키워드 매칭 + 유형 분류
        # 공백/특수문자(ㆍ·) 제거 후 비교
        t_clean = t_text.replace(" ", "").replace("ㆍ", "").replace("·", "")
        sec_type = None

        # 미상환 잔액 관련 TITLE은 제외
        if "미상환" in t_clean:
            continue
        # "기타금융부채" 같은 것은 제외 (매입채무 관련)
        if "매입채무" in t_clean or "기타금융자산" in t_clean:
            continue

        # 통합 패턴: 차입금+사채
        if ("차입금" in t_clean and ("사채" in t_clean or "회사채" in t_clean)):
            sec_type = "차입금_사채"
        # 분리 패턴: 차입금만
        elif "차입금" in t_clean:
            # "금융부채(차입금)", "금융상품부채-차입금", "N.차입금" 등
            sec_type = "차입금"
        # 분리 패턴: 사채만
        elif ("사채" in t_clean or "회사채" in t_clean):
            sec_type = "사채"
        # 금융부채 패턴 (GS건설 등): "장단기금융부채(차입금)"
        elif "금융부채" in t_clean:
            if "차입금" in t_text:
                sec_type = "차입금"
            elif "사채" in t_text or "회사채" in t_text:
                sec_type = "사채"

        if not sec_type:
            continue

        # 섹션 범위: 현재 TITLE ~ 다음 TITLE
        end_pos = all_titles[i + 1].start() if i + 1 < len(all_titles) else m.start() + 200000
        lines = _section_text(content, m.start(), end_pos)
        results.append({"type": sec_type, "lines": lines, "scope": scope})

    # TITLE로 못 찾으면 P 태그 fallback
    if not results:
        for pm in re.finditer(r"<P[^>]*>(.*?)</P>", content, re.IGNORECASE | re.DOTALL):
            pt = re.sub(r"<[^>]+>", "", pm.group(1)).strip()
            if re.match(r"\d+\.?\s*(차입금|사채)", pt):
                start = pm.start()
                next_sec = re.search(r"<P[^>]*>[^<]*\b(\d+)\.\s+(?!차입금|사채)", content[start + 100:])
                end = start + 100 + next_sec.start() if next_sec else start + 200000
                lines = _section_text(content, start, end)
                sec_type = "차입금_사채" if ("사채" in pt and "차입금" in pt) else (
                    "차입금" if "차입금" in pt else "사채")
                results.append({"type": sec_type, "lines": lines, "scope": "연결"})
                break

    return results


def _detect_footnote_unit(lines):
    """주석 lines에서 단위 감지 → 백만원 기준 승수.
    천원 → 0.001, 백만원 → 1.0, 억원 → 100, 기본 → 1.0"""
    for l in lines[:30]:
        cl = l.replace(" ", "")
        if "단위" in cl:
            if "천원" in cl:
                return 0.001
            if "억원" in cl:
                return 100.0
            if "백만원" in cl:
                return 1.0
    return 1.0  # default


def _parse_num_bb(s):
    """차입금/사채 숫자 파싱. 콤마 제거, 괄호 음수, 대시=0."""
    if not s:
        return None
    s = s.replace(",", "").replace(" ", "").strip()
    if s in ("-", "–", "―", ""):
        return 0
    if s.startswith("(") and s.endswith(")"):
        inner = s[1:-1]
        try:
            return -float(inner)
        except ValueError:
            return None
    try:
        v = float(s)
        return v
    except ValueError:
        return None


def _parse_rate_str(s):
    """이자율 문자열 정리. 0.0493 → '4.93', '3.83~5.30' 유지."""
    if not s:
        return None
    s = s.strip()
    if s in ("-", "–", "―", "", "0", "0.0", "0.0000"):
        return None
    # 범위 표현 (0.0383 ~ 0.0530)
    range_m = re.match(r"([\d.]+)\s*~\s*([\d.]+)", s)
    if range_m:
        lo, hi = float(range_m.group(1)), float(range_m.group(2))
        if lo < 1:  # 소수 표현 → %
            lo, hi = lo * 100, hi * 100
        return f"{lo:.2f}~{hi:.2f}"
    # 단일 값
    try:
        v = float(s.replace("%", ""))
        if v < 1 and v > 0:  # 소수 표현
            v = v * 100
        if v == 0:
            return None
        return f"{v:.2f}"
    except ValueError:
        pass
    # CD(3M)+0.0185 같은 기준금리 표현
    if "CD" in s or "SOFR" in s or "KORIBOR" in s:
        return s
    return s


def _parse_xbrl_block(lines):
    """XBRL 피벗 구조에서 당기 블록의 이름/이자율/만기/금액을 추출.
    패턴: 차입금명칭 → [합계 + 개별이름들] → (발행연도→날짜들) → (만기→날짜들)
          → (범위→스킵) → 이자율 → 금액마커 → [합계금액 + 개별금액들]
    첫 번째 값은 항상 합계 → 스킵하고 개별 항목만 반환.
    반환: [{"name", "lender", "rate", "maturity", "amount"}]
    """
    # 당기 블록 추출
    start_idx = 0
    end_idx = len(lines)
    for idx, l in enumerate(lines):
        if l.strip() == "당기":
            start_idx = idx
            break
    for idx in range(start_idx + 1, len(lines)):
        if lines[idx].strip() == "전기":
            end_idx = idx
            break
    block = lines[start_idx:end_idx]

    names = []       # 개별 항목 이름 (합계 제외)
    rates_raw = []   # 이자율 값들
    maturities = []  # 만기일
    issue_dates = [] # 발행일
    amounts = []     # 금액
    phase = "scan"
    skip_total = True  # 첫 번째 값(합계) 스킵 플래그

    SKIP_LABELS = {"합계", "소계", "범위", "범위합계", "하위범위", "상위범위",
                   "차입금명칭", "차입금명칭합계", "사채종류", "사채종류합계"}

    for l in block:
        cl = l.replace(" ", "").strip()

        # phase 전환 마커
        if "차입금명칭" in cl or "사채종류" in cl:
            phase = "names"
            skip_total = True
            continue
        if cl == "발행연도" or cl == "발행일":
            phase = "issue_dates"
            skip_total = True
            continue
        if "만기" in cl and phase in ("issue_dates", "names", "scan"):
            phase = "maturities"
            skip_total = True
            continue
        if "이자율" in cl:
            phase = "rates"
            skip_total = True
            continue
        if cl.startswith("범위") or cl == "하위범위" or cl == "상위범위":
            if phase == "names":
                phase = "skip_ranges"
            continue
        if phase == "skip_ranges":
            if "이자율" in cl:
                phase = "rates"
                skip_total = True
                continue
            continue
        # 금액 마커
        if cl in ("유동차입금", "명목금액") or "명목금액" in cl:
            phase = "amounts"
            skip_total = True
            continue
        if cl in ("단기사채", "유동성사채") and phase in ("rates", "names"):
            phase = "amounts_header"
            continue
        if phase == "amounts_header":
            if cl == "사채" or "차입금" in cl:
                continue
            phase = "amounts"
            skip_total = True

        # 데이터 수집
        if phase == "names":
            if cl in SKIP_LABELS:
                continue
            # 카테고리 헤더 (단기차입금, 장기차입금, 사채)
            if cl in ("단기차입금", "장기차입금", "사채"):
                continue
            # 내부 인덱스 라벨 (단기차입금_1, 사채_2 등)
            if re.match(r"(단기|장기)?차입금_\d+$", cl) or re.match(r"사채_\d+$", cl):
                continue
            # 통화 라벨 (원화, USD 등)
            if cl in ("원화", "USD", "외화"):
                continue
            if cl:
                names.append(l.strip())

        elif phase == "issue_dates":
            if re.match(r"\d{4}-\d{2}-\d{2}", cl):
                if skip_total:
                    skip_total = False
                    continue
                issue_dates.append(cl)
            elif _parse_num_bb(cl) is not None:
                continue

        elif phase == "maturities":
            if re.match(r"\d{4}-\d{2}-\d{2}", cl):
                if skip_total:
                    skip_total = False
                    continue
                maturities.append(cl)
            elif _parse_num_bb(cl) is not None:
                continue

        elif phase == "rates":
            v = _parse_num_bb(cl)
            if v is not None:
                if skip_total:
                    skip_total = False
                    continue
                rates_raw.append(v)

        elif phase == "amounts":
            v = _parse_num_bb(cl)
            if v is not None:
                if skip_total:
                    skip_total = False
                    continue
                amounts.append(v)

    # 이름과 매칭
    result = []
    for ni, name in enumerate(names):
        # 이름에서 차입처 분리: "무역금융 국민은행" → name, lender
        parts = name.split(None, 1)
        if len(parts) == 2:
            n, lender = parts
        else:
            n, lender = name, ""

        rate_val = rates_raw[ni] if ni < len(rates_raw) else None
        rate_str = _parse_rate_str(str(rate_val)) if rate_val is not None else None
        mat = maturities[ni] if ni < len(maturities) else None
        amt = amounts[ni] if ni < len(amounts) else None

        result.append({
            "name": n,
            "lender": lender,
            "rate": rate_str,
            "maturity": mat,
            "amount": amt,
        })
    return result


def _parse_inline_borrowings(lines, unit_mult):
    """인라인 반복 구조 파싱 (대우건설 등).
    패턴: 차입금명칭_N → 통화 → 차입처 → 이자율/기준이자율 → 금액 반복.
    당기 블록만 사용."""
    items = []
    # 당기 블록
    start_idx = 0
    end_idx = len(lines)
    for idx, l in enumerate(lines):
        if l.strip() == "당기":
            start_idx = idx
            break
    for idx in range(start_idx + 1, len(lines)):
        if lines[idx].strip() in ("전기", "②", "③"):
            end_idx = idx
            break
    block = lines[start_idx:end_idx]

    CURRENCY = {"원화", "USD", "외화", "EUR", "JPY", "CNY", "AUD"}
    i = 0
    while i < len(block):
        cl = block[i].replace(" ", "").strip()
        # 차입금명칭_N 또는 사채_N 감지
        if re.match(r"(단기|장기)?차입금_\d+$", cl) or re.match(r"사채_\d+$", cl):
            # 다음 줄들에서 통화→차입처→이자율→금액 수집
            j = i + 1
            currency = None
            lender = None
            rate = None
            amount = None

            while j < len(block) and j < i + 8:
                val = block[j].strip()
                val_clean = val.replace(" ", "")

                if val_clean in CURRENCY:
                    currency = val_clean
                    j += 1
                    continue

                # 이자율 패턴: 0.0511 또는 CD(3M)+0.0185 또는 0.0523~0.0539
                if rate is None and (re.match(r"^0\.\d+$", val_clean) or
                                     "CD" in val_clean or "MOR" in val_clean or "SOFR" in val_clean or
                                     re.match(r"^0\.\d+\s*~\s*0\.\d+$", val_clean)):
                    rate = _parse_rate_str(val_clean)
                    j += 1
                    continue

                # 금액 (큰 숫자 또는 0)
                v = _parse_num_bb(val_clean)
                if v is not None and (v == 0 or abs(v) >= 100):
                    if v == 0 and amount is None:
                        # 0이면 다음 줄에 실제 금액 있을 수 있음 (다열 구조)
                        amount = 0
                        j += 1
                        continue
                    if v != 0:
                        amount = v
                    j += 1
                    break

                # 차입처 (텍스트)
                if lender is None and val_clean and _parse_num_bb(val_clean) is None:
                    # 다음 차입금명칭_N이 아닌지 확인
                    if not re.match(r"(단기|장기)?차입금_\d+$", val_clean) and not re.match(r"사채_\d+$", val_clean):
                        lender = val
                        j += 1
                        continue

                j += 1

            if amount is not None and amount != 0:
                items.append({
                    "category": "단기",
                    "name": lender or "",
                    "lender": "",
                    "rate": rate,
                    "amount": round(amount * unit_mult),
                })
            i = j
        else:
            i += 1

    subtotals = {
        "short_term_total": sum(it["amount"] for it in items) if items else None,
        "long_term_total": None,
        "current_portion_lt": None,
        "pv_discount": None,
    }
    return {"items": items, "subtotals": subtotals}


def _parse_label_value_borrowings(lines, unit_mult):
    """라벨→숫자 쌍 반복 구조 파싱 (GS건설/삼성물산/한화/효성중공업/동부건설 등).
    패턴: 당기 → (단위:백만원) → 라벨 → 숫자 → 라벨 → 숫자 → ... → 전기
    복수열(비금융/금융/합계) 구조도 지원: 마지막 숫자(합계열)를 사용."""
    items = []
    subtotals = {
        "short_term_total": None,
        "long_term_total": None,
        "current_portion_lt": None,
        "pv_discount": None,
    }

    # 당기 블록 추출
    start_idx = 0
    end_idx = len(lines)
    for idx, l in enumerate(lines):
        if l.strip() == "당기":
            start_idx = idx
            break
    for idx in range(start_idx + 1, len(lines)):
        cl = lines[idx].strip()
        if cl == "전기":
            end_idx = idx
            break

    block = lines[start_idx:end_idx]

    # 헤더 스킵 (단위, 공시금액, 비금융업/금융업/합계 등)
    i = 0
    num_cols = 1  # 금액 열 수 (한화: 비금융/금융/합계 → 3열)
    while i < len(block):
        cl = block[i].replace(" ", "")
        if "단위" in cl:
            i += 1
            continue
        if cl in ("공시금액", "총장부금액"):
            i += 1
            continue
        if "업종" in cl and "합계" in cl:
            i += 1
            continue
        if cl in ("비금융업", "금융업", "유동", "비유동"):
            i += 1
            # 금액 열 수 추정: 연속 헤더 수
            num_cols = max(num_cols, 2)
            while i < len(block) and block[i].replace(" ", "") in ("금융업", "업종합계", "합계", "비금융업", "유동", "비유동"):
                num_cols += 1
                i += 1
            continue
        if cl in ("현재가치할인차금", "상환할증금", "전환권조정", "장부금액합계"):
            # 동부건설 다열 구조 — 헤더 스킵
            i += 1
            continue
        break

    # 라벨→숫자 파싱
    while i < len(block):
        label = block[i].strip()
        cl = label.replace(" ", "")

        # 설명 텍스트 스킵 (길이 40자 이상)
        if len(label) > 40:
            i += 1
            continue
        # 중복 라벨 스킵 (효성중공업: "단기차입금" → "단기차입금" → "설명")
        if i + 1 < len(block) and block[i + 1].strip() == label:
            i += 1
            continue

        # 숫자 수집 (num_cols개 또는 최대)
        nums = []
        j = i + 1
        while j < len(block) and len(nums) < max(num_cols, 5):
            v = _parse_num_bb(block[j].replace(" ", ""))
            if v is not None:
                nums.append(v)
                j += 1
            else:
                break

        if nums:
            # 금액: 마지막 열 (합계열) 또는 단일열
            # 동부건설은 5열(총장부/할인/할증/전환/합계) → 마지막
            amt = nums[-1] if num_cols > 1 and len(nums) >= num_cols else nums[0]
            amt = round(amt * unit_mult)

            if "단기차입금" in cl:
                items.append({"category": "단기", "name": "단기차입금", "lender": "", "rate": None, "amount": amt})
                subtotals["short_term_total"] = amt
            elif "장기차입금" in cl and "유동" not in cl:
                items.append({"category": "장기", "name": "장기차입금", "lender": "", "rate": None, "amount": amt})
                subtotals["long_term_total"] = amt
            elif "유동성장기" in cl or "유동성차입금" in cl:
                items.append({"category": "단기", "name": "유동성장기부채", "lender": "", "rate": None, "amount": amt})
            elif "유동성사채" in cl or ("유동" in cl and "사채" in cl):
                items.append({"category": "사채", "name": "유동성사채", "lender": "", "rate": None, "amount": amt})
            elif "사채" in cl and "할인" not in cl and "할증" not in cl:
                items.append({"category": "사채", "name": "사채", "lender": "", "rate": None, "amount": amt})
            elif "할인" in cl:
                items.append({"category": "기타", "name": "사채할인발행차금", "lender": "", "rate": None, "amount": amt})
            elif "전환사채" in cl:
                items.append({"category": "사채", "name": "전환사채", "lender": "", "rate": None, "amount": amt})
            elif "비유동차입금" in cl:
                items.append({"category": "장기", "name": "비유동차입금", "lender": "", "rate": None, "amount": amt})
                subtotals["long_term_total"] = amt
            elif "유동차입금" in cl:
                pass  # 카테고리 헤더
            elif "합계" in cl or "소계" in cl:
                pass  # 합계 스킵
            elif "유동성" in cl and "차감" in cl:
                subtotals["current_portion_lt"] = amt
            elif "리스" in cl or "파생" in cl or "금융보증" in cl or "임대" in cl or "상환" in cl:
                pass  # 리스/파생상품 등 비차입금 항목 스킵
            else:
                items.append({"category": "기타", "name": label, "lender": "", "rate": None, "amount": amt})
            i = j
        else:
            i += 1

    return {"items": items, "subtotals": subtotals}


def _parse_sequential_detail(lines, unit_mult, category="단기"):
    """순차 반복 상세 구조 파싱 (GS건설 등).
    패턴: 차입처 → 만기(YYYY-MM-DD) → 이자율 → 금액 → (설명) 반복.
    차입금명칭 마커 이후, 차입금명칭 합계까지.
    """
    items = []
    # 당기 블록
    start_idx = 0
    end_idx = len(lines)
    for idx, l in enumerate(lines):
        if l.strip() == "당기":
            start_idx = idx; break
    for idx in range(start_idx + 1, len(lines)):
        if lines[idx].strip() == "전기":
            end_idx = idx; break

    block = lines[start_idx:end_idx]

    # 차입금명칭 마커 이후부터 파싱
    name_start = 0
    for idx, l in enumerate(block):
        if "차입금명칭" in l.replace(" ", "") and "합계" not in l.replace(" ", ""):
            name_start = idx + 1; break

    # 카테고리 라벨 (원화단기차입금, 외화단기차입금, 종속기업 등) — 스킵
    CATEGORY_LABELS = {"원화단기차입금", "외화단기차입금", "원화장기차입금", "외화장기차입금",
                       "종속기업단기차입금", "종속기업장기차입금", "종속기업외화사채",
                       "확정금리원화사채", "외화사채"}

    i = name_start
    while i < len(block):
        l = block[i].strip()
        cl = l.replace(" ", "")

        # 합계 → 종료
        if "차입금명칭" in cl and "합계" in cl:
            break

        # 카테고리 라벨 → 스킵
        if cl in CATEGORY_LABELS:
            i += 1; continue

        # 차감 행
        if "차감" in cl or "유동성대체" in cl or "현재가치할인차금" in cl:
            # 다음 숫자를 찾아서 차감 항목으로
            for j in range(i + 1, min(i + 5, len(block))):
                v = _parse_num_bb(block[j].replace(" ", ""))
                if v is not None:
                    items.append({"category": category, "name": l, "lender": "",
                                  "rate": None, "amount": round(v * unit_mult)})
                    i = j + 1; break
            else:
                i += 1
            continue

        # 설명 텍스트 스킵 (40자 이상)
        if len(l) > 40:
            i += 1; continue

        # 차입처명 감지: 숫자/날짜/이자율이 아닌 텍스트
        if _parse_num_bb(cl) is None and not re.match(r"\d{4}-\d{2}-\d{2}", cl):
            lender = l
            # 다음 줄들에서 만기/이자율/금액 수집
            maturity = None
            rate = None
            amount = None
            j = i + 1
            while j < len(block) and j < i + 8:
                val = block[j].strip()
                val_clean = val.replace(" ", "")

                # 다음 차입처 or 카테고리 or 합계 → 중단
                if val_clean in CATEGORY_LABELS or ("차입금명칭" in val_clean and "합계" in val_clean):
                    break
                if "차감" in val_clean:
                    break

                # 만기 (YYYY-MM-DD)
                if re.match(r"\d{4}-\d{2}-\d{2}", val_clean) and not maturity:
                    maturity = val_clean
                    j += 1; continue

                # 이자율 (0.0xxx, 3M CD+..., 범위)
                if rate is None and (re.match(r"^0\.\d+", val_clean) or
                                     "CD" in val or "SOFR" in val or "MOR" in val or
                                     "EURIBOR" in val or "TR" in val or "CDI" in val or "IPCA" in val):
                    rate = _parse_rate_str(val_clean)
                    j += 1; continue

                # 금액
                v = _parse_num_bb(val_clean)
                if v is not None:
                    amount = v
                    j += 1; break

                # 설명 텍스트 (긴 문장)
                if len(val) > 30:
                    j += 1; continue

                # 다른 차입처명일 수 있음 → 이 항목은 금액 없이 종료
                if _parse_num_bb(val_clean) is None and not re.match(r"\d{4}-\d{2}-\d{2}", val_clean):
                    break

                j += 1

            if amount is not None and amount != 0:
                items.append({
                    "category": category,
                    "name": lender,
                    "lender": "",
                    "rate": rate,
                    "maturity": maturity,
                    "amount": round(amount * unit_mult),
                })
            i = j
        else:
            i += 1

    subtotals = {
        "short_term_total": None, "long_term_total": None,
        "current_portion_lt": None, "pv_discount": None,
    }
    regular = [it for it in items if "차감" not in it["name"] and "할인" not in it["name"]]
    deductions = [it for it in items if "차감" in it["name"] or "할인" in it["name"]]
    if category == "단기":
        subtotals["short_term_total"] = sum(it["amount"] for it in regular) if regular else None
    else:
        subtotals["long_term_total"] = sum(it["amount"] for it in regular) if regular else None
    for d in deductions:
        if "유동" in d["name"]:
            subtotals["current_portion_lt"] = d["amount"]
        elif "할인" in d["name"]:
            subtotals["pv_discount"] = d["amount"]

    return {"items": items, "subtotals": subtotals}


def _parse_borrowings_from_lines(lines, unit_mult):
    """text lines에서 차입금 항목 파싱 (구조 자동 감지).
    반환: {"items": [...], "subtotals": {...}}
    """
    # 상세 테이블 감지 (GS건설 등): "단기차입금에 대한 세부 정보" / "장기차입금에 대한 세부 정보" 마커
    detail_sections = []
    for idx, l in enumerate(lines):
        cl = l.replace(" ", "")
        if "단기차입금에대한세부" in cl or "단기차입금상세" in cl:
            detail_sections.append(("단기", idx))
        elif "장기차입금에대한세부" in cl or "장기차입금상세" in cl:
            detail_sections.append(("장기", idx))

    if detail_sections:
        all_items = []
        all_subtotals = {"short_term_total": None, "long_term_total": None,
                         "current_portion_lt": None, "pv_discount": None}
        for di, (cat, start) in enumerate(detail_sections):
            # 끝: 다음 상세 섹션 or 전체 끝
            end = detail_sections[di + 1][1] if di + 1 < len(detail_sections) else len(lines)
            sub_lines = lines[start:end]
            result = _parse_sequential_detail(sub_lines, unit_mult, category=cat)
            all_items.extend(result["items"])
            st = result["subtotals"]
            if st.get("short_term_total") is not None:
                all_subtotals["short_term_total"] = st["short_term_total"]
            if st.get("long_term_total") is not None:
                all_subtotals["long_term_total"] = st["long_term_total"]
            if st.get("current_portion_lt") is not None:
                all_subtotals["current_portion_lt"] = st["current_portion_lt"]
            if st.get("pv_discount") is not None:
                all_subtotals["pv_discount"] = st["pv_discount"]
        if all_items:
            return {"items": all_items, "subtotals": all_subtotals}
        # 상세 마커가 있었지만 파싱 실패 → 아래 fallback으로

    # 요약표 구조 감지 (SK에코플랜트 패턴): "구분" + "당기말"
    for l in lines[:20]:
        cl = l.replace(" ", "")
        if cl in ("구분", "구 분"):
            idx = lines.index(l)
            for j in range(idx + 1, min(idx + 5, len(lines))):
                if "당기말" in lines[j] or "전기말" in lines[j]:
                    return _parse_summary_borrowings(lines, unit_mult)
            break

    # 인라인 반복 구조 감지 (대우건설 패턴): 차입금명칭_N
    has_inline = any(re.match(r"(단기|장기)?차입금_\d+$", l.replace(" ", "").strip())
                     for l in lines[:100])
    if has_inline:
        return _parse_inline_borrowings(lines, unit_mult)

    # 라벨→숫자 쌍 구조 감지 (삼성물산/한화/효성/동부건설):
    # "공시금액" 또는 "총장부금액" 헤더, 또는 "당기" 다음에 바로 라벨→숫자
    for l in lines[:20]:
        cl = l.replace(" ", "")
        if cl in ("공시금액", "총장부금액") or (cl in ("비금융업", "금융업") ):
            return _parse_label_value_borrowings(lines, unit_mult)
    # "당기" 다음에 단위+라벨+숫자 패턴이면 라벨-값 구조
    for idx, l in enumerate(lines[:15]):
        if l.strip() == "당기":
            # 당기 다음 5줄 안에 "단기차입금" 등 라벨이 있는지
            for j in range(idx + 1, min(idx + 8, len(lines))):
                cj = lines[j].replace(" ", "")
                if "단기차입금" in cj or "장기차입금" in cj or "사채" in cj:
                    return _parse_label_value_borrowings(lines, unit_mult)
            break

    # XBRL 피벗 구조 (현대건설)
    parsed = _parse_xbrl_block(lines)

    items = []
    for p in parsed:
        amt = round(p["amount"] * unit_mult) if p["amount"] is not None else 0
        items.append({
            "category": "단기",  # 단기/장기 구분은 섹션 컨텍스트로
            "name": p["name"],
            "lender": p["lender"],
            "rate": p["rate"],
            "amount": amt,
        })

    # 카테고리는 원본 섹션 라벨로 설정
    # (1)/(2) 서브섹션 번호로 단기/장기 구분
    for l in lines[:5]:
        cl = l.replace(" ", "")
        if "장기차입금" in cl or "장기" in cl:
            for it in items:
                it["category"] = "장기"
            break

    subtotals = {
        "short_term_total": None,
        "long_term_total": None,
        "current_portion_lt": None,
        "pv_discount": None,
    }
    short = [it for it in items if it["category"] == "단기"]
    long = [it for it in items if it["category"] == "장기"]
    if short:
        subtotals["short_term_total"] = sum(it["amount"] for it in short)
    if long:
        subtotals["long_term_total"] = sum(it["amount"] for it in long)

    return {"items": items, "subtotals": subtotals}


def _parse_summary_borrowings(lines, unit_mult):
    """요약 구조 파싱 (SK에코플랜트 등): 구분 | 당기말(유동/비유동) | 전기말(유동/비유동)"""
    items = []
    subtotals = {
        "short_term_total": None,
        "long_term_total": None,
        "current_portion_lt": None,
        "pv_discount": None,
    }

    i = 0
    # 헤더 스킵
    while i < len(lines):
        cl = lines[i].replace(" ", "")
        if cl in ("구분", "구 분"):
            i += 1
            break
        i += 1
    while i < len(lines) and lines[i].replace(" ", "") in ("당기말", "전기말", "유동", "비유동"):
        i += 1

    while i < len(lines):
        label = lines[i].strip()
        cl = label.replace(" ", "")

        if cl.startswith("(2)") or cl.startswith("(3)") or cl.startswith("②"):
            break
        if not cl or cl in ("합계", "합 계", "소계", "소 계"):
            # 숫자 스킵
            i += 1
            while i < len(lines) and _parse_num_bb(lines[i].replace(" ", "")) is not None:
                i += 1
            continue

        # 숫자 수집 (당기유동 + 당기비유동)
        nums = []
        j = i + 1
        while j < len(lines) and len(nums) < 4:
            v = _parse_num_bb(lines[j].replace(" ", ""))
            if v is not None:
                nums.append(v)
                j += 1
            else:
                break

        if len(nums) >= 2:
            total_cur = round((nums[0] + nums[1]) * unit_mult)

            if "단기차입금" in cl:
                items.append({"category": "단기", "name": "단기차입금", "lender": "", "rate": None, "amount": total_cur})
                subtotals["short_term_total"] = total_cur
            elif "장기차입금" in cl:
                items.append({"category": "장기", "name": "장기차입금", "lender": "", "rate": None, "amount": total_cur})
                subtotals["long_term_total"] = total_cur
            elif "사채" in cl and "전자" not in cl:
                items.append({"category": "사채", "name": "사채", "lender": "", "rate": None, "amount": total_cur})
            elif "전자단기사채" in cl:
                items.append({"category": "단기", "name": "전자단기사채", "lender": "", "rate": None, "amount": total_cur})
            else:
                items.append({"category": "기타", "name": label, "lender": "", "rate": None, "amount": total_cur})
            i = j
        else:
            i += 1

    return {"items": items, "subtotals": subtotals}


def _parse_bonds_from_lines(lines, unit_mult):
    """사채 섹션 text lines에서 사채 항목 파싱 (XBRL 또는 상세 테이블).
    반환: {"items": [...], "subtotals": {...}}
    """
    bond_subtotals = {"subtotal": None, "current_portion": None, "discount": None, "total": None}

    # 순차 반복 상세 (GS건설 사채): "사채에 대한 세부 정보" + "차입금명칭"
    has_seq_detail = any("사채에대한세부" in l.replace(" ", "") for l in lines[:10])
    if has_seq_detail:
        result = _parse_sequential_detail(lines, unit_mult, category="사채")
        # 사채 형식으로 변환
        items = []
        for it in result.get("items", []):
            if "차감" in it["name"] or "할인" in it["name"]:
                continue
            items.append({
                "name": it["name"],
                "maturity": it.get("maturity"),
                "rate": it.get("rate"),
                "amount": it["amount"],
            })
        deductions = [it for it in result.get("items", []) if "차감" in it["name"] or "할인" in it["name"]]
        if items:
            bond_subtotals["subtotal"] = sum(it["amount"] for it in items)
        for d in deductions:
            if "유동" in d["name"]:
                bond_subtotals["current_portion"] = d["amount"]
            elif "할인" in d["name"]:
                bond_subtotals["discount"] = d["amount"]
        return {"items": items, "subtotals": bond_subtotals}

    # 상세 사채표 (발행회사/발행일/만기일/이자율/금액) — SK에코플랜트 등
    has_detail = any("발행회사" in l or ("발행일" in l.replace(" ", "") and "만기" not in l)
                     for l in lines[:30])
    if has_detail:
        return _parse_bonds_detail(lines, unit_mult)

    # 인라인 반복 구조 (대우건설 패턴)
    has_inline = any(re.match(r"사채_\d+$", l.replace(" ", "").strip())
                     for l in lines[:100])
    if has_inline:
        result = _parse_inline_borrowings(lines, unit_mult)
        # 차입금 형태를 사채 형태로 변환
        items = []
        for it in result.get("items", []):
            items.append({
                "name": it["name"],
                "maturity": None,
                "rate": it.get("rate"),
                "amount": it["amount"],
            })
        if items:
            bond_subtotals["subtotal"] = sum(it["amount"] for it in items)
        return {"items": items, "subtotals": bond_subtotals}

    # XBRL 피벗 구조
    parsed = _parse_xbrl_block(lines)
    items = []
    for p in parsed:
        amt = round(p["amount"] * unit_mult) if p["amount"] is not None and p["amount"] != 0 else None
        if amt is None or amt == 0:
            continue
        items.append({
            "name": p["name"],
            "maturity": p["maturity"],
            "rate": p["rate"],
            "amount": amt,
        })

    if items:
        bond_subtotals["subtotal"] = sum(it["amount"] for it in items)

    return {"items": items, "subtotals": bond_subtotals}


def _parse_bonds_detail(lines, unit_mult):
    """사채 상세 표 파싱 (SK에코플랜트 등).
    패턴: 발행회사 → 구분(사채명) → 발행일 → 만기일 → 이자율 → 당기말 → 전기말 반복.
    """
    items = []
    i = 0
    # 헤더 찾기
    while i < len(lines):
        cl = lines[i].replace(" ", "")
        if "발행회사" in cl:
            break
        i += 1
    # 헤더 행 스킵
    i += 1
    while i < len(lines):
        cl = lines[i].replace(" ", "")
        if cl in ("구분", "발행일", "만기일", "이자율", "당기말", "전기말"):
            i += 1
            continue
        break

    # 각 행 파싱: 발행회사 → 구분 → 발행일 → 만기일 → 이자율(%) → 당기말금액 → 전기말금액
    while i < len(lines):
        cl = lines[i].replace(" ", "")
        if "소계" in cl or "합계" in cl or "사채할인" in cl or "사채할증" in cl:
            break
        if cl.startswith("(") and cl[1:2].isdigit():
            break

        # 발행회사명 (긴 텍스트)
        if len(cl) > 3 and _parse_num_bb(cl) is None and "%" not in cl:
            # issuer = lines[i].strip()  # 발행회사는 사용 안 함
            i += 1
            # 구분 (사채명)
            if i >= len(lines):
                break
            bond_name = lines[i].strip()
            i += 1
            # 발행일
            if i < len(lines) and re.match(r"\d{4}\.\d{2}", lines[i].strip()):
                i += 1  # skip 발행일
            # 만기일
            maturity = None
            if i < len(lines) and re.match(r"\d{4}\.\d{2}", lines[i].strip()):
                maturity = lines[i].strip()
                i += 1
            # 이자율
            rate = None
            if i < len(lines):
                rv = lines[i].strip()
                if "%" in rv:
                    rate = rv.replace("%", "").strip()
                    i += 1
                elif _parse_num_bb(rv) is not None:
                    v = _parse_num_bb(rv)
                    if v is not None and 0 < abs(v) < 20:
                        rate = f"{v:.2f}"
                        i += 1
            # 당기말 금액
            amount = None
            if i < len(lines):
                v = _parse_num_bb(lines[i].replace(" ", ""))
                if v is not None:
                    amount = v
                    i += 1
            # 전기말 스킵
            if i < len(lines) and _parse_num_bb(lines[i].replace(" ", "")) is not None:
                i += 1

            if bond_name and amount is not None and amount != 0:
                items.append({
                    "name": bond_name,
                    "maturity": maturity,
                    "rate": rate,
                    "amount": round(amount * unit_mult),
                })
        else:
            i += 1

    subtotals = {"subtotal": None, "current_portion": None, "discount": None, "total": None}
    if items:
        subtotals["subtotal"] = sum(it["amount"] for it in items)
    return {"items": items, "subtotals": subtotals}


def parse_borrowings_bonds(content):
    """차입금 및 사채 주석 파싱 — 메인 오케스트레이터.
    반환: {"borrowings": {...}, "bonds": {...}, "source": "연결"} or None
    """
    sections = _find_footnote_sections(content)
    if not sections:
        return None

    result = {
        "borrowings": {"items": [], "subtotals": {}},
        "bonds": {"items": [], "subtotals": {}},
        "source": sections[0].get("scope", "연결"),
    }

    for sec in sections:
        lines = sec["lines"]
        unit_mult = _detect_footnote_unit(lines)

        if sec["type"] == "차입금_사채":
            # 통합 섹션 — (2) 사채 마커로 분할
            split_idx = None
            for idx, l in enumerate(lines):
                cl = l.replace(" ", "")
                if re.match(r"\(2\)\s*사채", cl) or re.match(r"②\s*사채", cl):
                    split_idx = idx
                    break
                if "사채" in cl and ("당기말" in cl or "전기말" in cl) and idx > 10:
                    split_idx = idx
                    break

            borrow_lines = lines[:split_idx] if split_idx else lines
            bond_lines = lines[split_idx:] if split_idx else []

            result["borrowings"] = _parse_borrowings_from_lines(borrow_lines, unit_mult)
            if bond_lines:
                result["bonds"] = _parse_bonds_from_lines(bond_lines, unit_mult)

        elif sec["type"] == "차입금":
            # 단기/장기/사채 서브섹션 분리
            sub_sections = []
            cur_start = 0
            for idx, l in enumerate(lines):
                cl = l.replace(" ", "")
                if re.match(r"\(\d\)", cl) and idx > 0:
                    sub_sections.append(lines[cur_start:idx])
                    cur_start = idx
            sub_sections.append(lines[cur_start:])

            for sub in sub_sections:
                if not sub:
                    continue
                first = sub[0].replace(" ", "")
                if "사채" in first:
                    bd = _parse_bonds_from_lines(sub, unit_mult)
                    if bd["items"]:
                        result["bonds"] = bd
                elif "장기" in first:
                    br = _parse_borrowings_from_lines(sub, unit_mult)
                    for it in br["items"]:
                        it["category"] = "장기"
                    result["borrowings"]["items"].extend(br["items"])
                    if br["subtotals"].get("long_term_total") is not None:
                        result["borrowings"]["subtotals"]["long_term_total"] = br["subtotals"]["long_term_total"]
                    elif br["items"]:
                        result["borrowings"]["subtotals"]["long_term_total"] = sum(it["amount"] for it in br["items"])
                else:
                    # 단기차입금 또는 전체
                    br = _parse_borrowings_from_lines(sub, unit_mult)
                    for it in br["items"]:
                        it["category"] = "단기"
                    result["borrowings"]["items"].extend(br["items"])
                    if br["subtotals"].get("short_term_total") is not None:
                        result["borrowings"]["subtotals"]["short_term_total"] = br["subtotals"]["short_term_total"]
                    elif br["items"]:
                        result["borrowings"]["subtotals"]["short_term_total"] = sum(it["amount"] for it in br["items"])

        elif sec["type"] == "사채":
            bd = _parse_bonds_from_lines(lines, unit_mult)
            result["bonds"] = bd

    if not result["borrowings"].get("items") and not result["bonds"].get("items"):
        return None

    return result


# ──────────────────────────────────────────────
# LLM 하이브리드 파싱 — raw section 추출기
# ──────────────────────────────────────────────

def extract_borrowings_raw_sections(content):
    """차입금/사채/금융상품부채/만기분석 관련 raw text 섹션을 모두 추출.
    LLM 파서에 그대로 전달하기 위함. 별도 재무제표 주석은 제외 (연결 우선).

    반환: [{"title": str, "lines": [str], "source_pos": int}]
    """
    title_pat = re.compile(r"<TITLE[^>]*>(.*?)</TITLE>", re.IGNORECASE | re.DOTALL)
    titles = list(title_pat.finditer(content))

    KEYWORDS = ("차입금", "사채", "회사채", "금융상품부채", "금융부채")
    EXCLUDE = ("미상환", "매입채무", "기타금융자산", "위험관리", "공정가치", "민감도")

    # 별도재무제표 영역 시작 위치: "별도재무제표" 또는 "별도 재무제표" 헤딩
    sep_pos = None
    for m in re.finditer(r"별도\s*재무제표(?:에\s*대한\s*주석)?", content):
        # TITLE 태그 또는 큰 헤딩일 가능성 높음
        # 위치가 충분히 후반부면 별도 영역 시작
        if m.start() > len(content) * 0.4:
            sep_pos = m.start()
            break

    sections = []
    seen_pos = set()
    seen_topic = set()  # 제목에서 (연결)/(별도)/숫자 prefix 제거한 정규화 키

    for i, m in enumerate(titles):
        t_text = re.sub(r"<[^>]+>", "", m.group(1)).strip()
        t_clean = t_text.replace(" ", "").replace("ㆍ", "").replace("·", "")

        # 별도재무제표 주석 제외 (TITLE에 (별도) 표기 또는 별도 영역 위치)
        if "(별도)" in t_text:
            continue
        if sep_pos and m.start() >= sep_pos:
            continue

        if any(ex in t_clean for ex in EXCLUDE):
            continue
        if not any(kw in t_clean for kw in KEYWORDS):
            continue

        end_pos = titles[i + 1].start() if i + 1 < len(titles) else m.start() + 200000
        if m.start() in seen_pos:
            continue
        seen_pos.add(m.start())

        # 토픽 정규화 (숫자 prefix, (연결)/(별도) 제거) → 동일 토픽 첫 매칭만
        topic = re.sub(r"^\d+\.?\s*", "", t_clean)
        topic = topic.replace("(연결)", "").replace("(별도)", "").strip()
        if topic in seen_topic:
            continue
        seen_topic.add(topic)

        lines = _section_text_with_tables(content, m.start(), end_pos)
        sections.append({
            "title": t_text,
            "lines": lines,
            "source_pos": m.start(),
            "_t_clean": t_clean,
        })

    # ── P-tag 헤딩 fallback ──
    # 일부 회사(SK에코·포스코·롯데 등)는 차입금 주석 헤딩을 <TITLE> 대신
    # <P>NN. 차입금[ 및 사채]</P> 형태로 마크업함. TITLE 토픽 0건일 때만 발동(회귀 방지).
    if not seen_topic:
        # 일부 회사(두산건설 분기보고서)는 헤딩이 직전 문단 꼬리의
        # <SPAN USERMARK="B">16. 사채 및 차입금 등</SPAN>으로만 존재 → SPAN 헤딩도 허용
        p_kw_pat = re.compile(
            r"<(?:P|SPAN)[^>]*>\s*(\d+)\.?\s*([^<]{1,40})\s*</(?:P|SPAN)>",
            re.IGNORECASE
        )
        # 모든 NN. 헤딩 (KEYWORD 무관) — 섹션 경계 식별용
        p_any_pat = re.compile(
            r"<(?:P|SPAN)[^>]*>\s*\d+\.?\s*[^<]{1,80}\s*</(?:P|SPAN)>",
            re.IGNORECASE
        )
        all_bounds = sorted(set(
            b.start() for b in p_any_pat.finditer(content)
            if not (sep_pos and b.start() >= sep_pos)
        ))

        for pm in p_kw_pat.finditer(content):
            if sep_pos and pm.start() >= sep_pos:
                continue
            # 노이즈 회피: 본문 시작 5% 이내(표지/목차) 제외
            if pm.start() < len(content) * 0.05:
                continue
            head_text = pm.group(2).strip()
            head_clean = head_text.replace(" ", "").replace("ㆍ", "").replace("·", "")
            if any(ex in head_clean for ex in EXCLUDE):
                continue
            if not any(kw in head_clean for kw in KEYWORDS):
                continue
            topic = head_clean.replace("(연결)", "").replace("(별도)", "").strip()
            if topic in seen_topic:
                continue
            seen_topic.add(topic)
            # 다음 NN. 헤딩(KEYWORD 무관) 위치까지를 끝으로
            end_pos = pm.start() + 200000
            for b in all_bounds:
                if b > pm.start():
                    end_pos = min(end_pos, b)
                    break
            if sep_pos:
                end_pos = min(end_pos, sep_pos)
            lines = _section_text_with_tables(content, pm.start(), end_pos)
            sections.append({
                "title": f"{pm.group(1)}. {head_text}",
                "lines": lines,
                "source_pos": pm.start(),
                "_t_clean": f"{pm.group(1)}.{head_clean}",
            })

    # 만기분석 표 추가 추출 (TITLE은 "위험관리"라서 제외되지만 표 자체는 차입금 만기 정보)
    # 엄격 매칭: "차입금 및 사채" 또는 "차입금 및 리스부채" 가까이에 만기 키워드가 있어야 함
    # (자산 만기분석 표를 잘못 잡지 않기 위함)
    maturity_anchors = []
    # 우선 anchor 후보: "차입금 및 사채" 또는 "차입금 및 리스부채" 텍스트
    for am in re.finditer(r"차입금\s*및\s*(?:사채|리스부채)", content):
        # 주변에 만기 분석 키워드가 있는지
        ctx_start = max(0, am.start() - 2500)
        ctx_end = min(len(content), am.end() + 3000)
        ctx = content[ctx_start:ctx_end]
        if not re.search(r"잔존\s*계약\s*만기|계약상\s*현금흐름|1년\s*이하.{0,30}1년~|1년\s*초과", ctx):
            continue
        # 자산 만기분석 표 회피: "기타채권"/"대출금" 키워드가 매우 가까이(±300자) 있으면 자산 표
        near = content[max(0, am.start() - 300):am.start() + 300]
        if "기타채권" in near or "대출금및사채" in near.replace(" ", ""):
            continue
        # 이미 수집된 섹션에 포함되어 있는지 확인
        already = any(s["source_pos"] <= am.start() <= s["source_pos"] + 200000 for s in sections)
        if already:
            continue
        # 별도 재무제표 영역 제외
        if sep_pos and am.start() >= sep_pos:
            continue
        maturity_anchors.append((ctx_start, ctx_end))

    # 중복 제거
    maturity_anchors = sorted(set(maturity_anchors))
    for s, e in maturity_anchors[:3]:  # 최대 3개
        lines = _section_text_with_tables(content, s, e)
        sections.append({
            "title": "만기분석 표",
            "lines": lines,
            "source_pos": s,
        })

    return sections


def extract_contingencies_raw_sections(content):
    """시트7 PF 우발부채 raw 추출.
    위치: 사업보고서 본문 'XI. 그 밖에 → 2. 우발부채 등에 관한 사항' 섹션의
    '다. 채무보증' + '라. 그 밖의 우발채무' 통합. PF 키워드 매칭 시 raw 반환.

    별도 재무제표 주석 '32. 우발부채 및 약정사항'은 제외 (회계 관점 — 본문이 PF 세부 풍부).

    반환: {"raw_text": str, "section_title": str, "source_pos": int} 또는 None
    """
    # ── '2. 우발부채 등에 관한 사항' 섹션 시작 위치 ──
    # TITLE 매칭 우선 (별도 주석 '32. 우발부채' 회피 위해 ^2\. 엄격 매칭)
    sec_start = None
    title_pat = re.compile(
        r"<TITLE[^>]*>\s*2\.\s*우발부채\s*등에\s*관한\s*사항\s*</TITLE>",
        re.IGNORECASE)
    m = title_pat.search(content)
    if m:
        sec_start = m.start()
    else:
        # P 헤딩 fallback
        p_pat = re.compile(
            r"<P[^>]*>\s*2\.\s*우발부채\s*등에\s*관한\s*사항\s*</P>",
            re.IGNORECASE)
        m = p_pat.search(content)
        if m:
            sec_start = m.start()
    if sec_start is None:
        return None

    # ── 섹션 끝 위치: 다음 '3. 제재' / '3. 작성기준' / 'XII.' TITLE ──
    sec_end = sec_start + 600000  # 안전 상한 (자회사 통합 공시 GS건설 등 대비)
    for pat in [r"<TITLE[^>]*>\s*3\.\s*제재", r"<TITLE[^>]*>\s*3\.\s*작성기준",
                r"<TITLE[^>]*>\s*XII\."]:
        em = re.search(pat, content[sec_start + 1000:])
        if em:
            cand = sec_start + 1000 + em.start()
            sec_end = min(sec_end, cand)

    lines = _section_text(content, sec_start, sec_end)
    if not lines:
        return None

    # ── 다./라. 마커 line index ──
    def find_sub(marker):
        for i, ln in enumerate(lines):
            if re.match(rf"^{re.escape(marker)}\.\s+\S", ln.strip()):
                return i
        return None

    da_idx = find_sub("다")
    ra_idx = find_sub("라")
    ma_idx = find_sub("마")
    end_idx = ma_idx if ma_idx else len(lines)

    PF_KWS = ("PF", "채무보증", "책임준공", "신용보강", "우발채무", "본PF",
              "브릿지", "지급보증", "수분양자")

    section_title_suffix = "(다.+라.)"
    raw_text = ""

    # ── Phase 1: 다./라. (일반 케이스) ──
    if da_idx is not None or ra_idx is not None:
        da_lines = []
        if da_idx is not None:
            da_end = ra_idx if ra_idx else end_idx
            da_lines = lines[da_idx:da_end]
        ra_lines = []
        if ra_idx is not None:
            ra_lines = lines[ra_idx:end_idx]
        candidate = "\n".join(da_lines + ra_lines).strip()
        # PF 키워드 풍부도 + size 검사 — 부족하면 Phase 2/3로 fall through.
        # 효성중공업처럼 다/라가 한 줄에 묶여있고 "현황 제공하지 않음"만 있는 케이스 회피.
        cnt = sum(candidate.count(kw) for kw in PF_KWS)
        if candidate and cnt >= 5 and len(candidate) >= 3000:
            raw_text = candidate

    # ── Phase 1b: 마/바/사 영역에 "특수관계자" 표 자동 추가 ──
    # 현대건설/대우 등은 본문 "바. 특수관계자를 위하여 제공하고 있는 자금보충 약정 등"
    # 섹션에 (1) 담보제공자산 (2) 지급보증 약정 표가 있음. Phase 1 결과에 합쳐줌.
    # raw_text가 이미 채워진 경우만 추가 (다/라 매칭 실패 시 Phase 2/3에서 처리).
    if raw_text:
        rp_kws = ("특수관계자에 대한 담보", "특수관계자에 대한 지급보증",
                  "특수관계자를 위하여", "특수관계자에게 제공",
                  "특수관계자에 대한 보증")
        # 마. 이후 모든 sub-marker 영역에서 특수관계자 표 영역 추출
        if ma_idx is not None:
            # 마 이후 모든 sub-marker 위치 찾기
            sub_pat = re.compile(r"^([가-하])\.\s+\S")
            sub_starts = [ma_idx]
            for i in range(ma_idx + 1, len(lines)):
                if sub_pat.match(lines[i].strip()) and len(lines[i].strip()) < 200:
                    sub_starts.append(i)
            sub_starts.append(len(lines))

            extra_lines = []
            for k in range(len(sub_starts) - 1):
                s, e = sub_starts[k], sub_starts[k + 1]
                if e <= s:
                    continue
                area_text = "\n".join(lines[s:e])
                # 특수관계자 표 키워드가 풍부한 영역만 추가 (≥2개)
                rp_cnt = sum(area_text.count(kw) for kw in rp_kws)
                if rp_cnt >= 2 and len(area_text) >= 500:
                    extra_lines.extend(lines[s:e])

            if extra_lines:
                raw_text = raw_text + "\n" + "\n".join(extra_lines)
                section_title_suffix = "(다.+라.+마이후 특수관계자 표)"

    # ── Phase 2: GS건설 같은 자회사 통합 (가. 모회사 / 나. 자회사) ──
    if not raw_text:
        gs_marker_pat = re.compile(
            r"^(?:3\)\s*채무보증|3\)\s*그\s*밖의\s*우발|\(1\)\s*PF\s*우발|채무보증\(인수약정\))"
        )
        pf_start = None
        for i, ln in enumerate(lines):
            if gs_marker_pat.match(ln.strip()):
                pf_start = i
                break
        if pf_start is not None:
            raw_text = "\n".join(lines[pf_start:]).strip()
            section_title_suffix = "(회사별 sub-marker fallback)"

    # ── Phase 3: 모든 sub-marker 영역 분할 → PF 키워드 풍부(≥10) 영역만 합산 ──
    # HL D&I(마.채무보증), 서희건설(바.채무보증), 계룡건설산업(가.PF/나.비PF),
    # 효성중공업(intro 영역에 PF 정보) 등 다/라 위치가 다른 케이스 일반화.
    if not raw_text:
        sub_pat_all = re.compile(r"^([가-하])\.\s")
        sub_indices = [0]  # intro 영역 포함
        for i, ln in enumerate(lines):
            if sub_pat_all.match(ln.strip()) and len(ln.strip()) < 200:
                if not sub_indices or sub_indices[-1] != i:
                    sub_indices.append(i)
        sub_indices.append(len(lines))

        pf_rich = []
        for k in range(len(sub_indices) - 1):
            s, e = sub_indices[k], sub_indices[k + 1]
            if e <= s:
                continue
            text = "\n".join(lines[s:e])
            cnt = sum(text.count(kw) for kw in PF_KWS)
            if cnt >= 10:
                pf_rich.append((s, e, cnt))
        if pf_rich:
            merged = []
            for s, e, _ in pf_rich:
                merged.extend(lines[s:e])
            raw_text = "\n".join(merged).strip()
            section_title_suffix = "(PF 키워드 영역 fallback)"

    if not raw_text:
        return None
    MAX_RAW = 150000  # 자회사 통합 공시(GS건설) + 지급보증 표 포함을 위해 확장
    if len(raw_text) > MAX_RAW:
        total_chars = len(raw_text)
        raw_text = raw_text[:MAX_RAW]
        raw_text += f"\n\n[※ 이하 원문 생략 — 전체 {total_chars}자 중 {MAX_RAW}자만 포함]"

    # PF 키워드 매칭 (없으면 시트7 비활성)
    PF_KEYWORDS = ("PF", "우발채무", "우발부채", "채무보증", "지급보증", "신용보강",
                   "책임준공", "프로젝트금융", "프로젝트 금융", "수분양자", "브릿지", "본PF")
    text_for_match = raw_text.replace(" ", "")
    if not any(kw.replace(" ", "") in text_for_match for kw in PF_KEYWORDS):
        return None

    return {
        "raw_text": raw_text,
        "section_title": f"2. 우발부채 등에 관한 사항 {section_title_suffix}",
        "source_pos": sec_start,
    }


def fetch_company_basic_info(corp_code):
    """DART /api/company.json — 회사 정형 기본정보.
    반환: {corp_name, ceo_nm, est_dt, jurir_no, bizr_no, adres, hm_url, induty_code, ...}
    실패 시 None.
    """
    if not corp_code:
        return None
    url = (f"https://opendart.fss.or.kr/api/company.json"
           f"?crtfc_key={DART_API_KEY}&corp_code={corp_code}")
    try:
        import json
        data = json.loads(_urlopen_retry(url, timeout=30).decode("utf-8"))
        if data.get("status") != "000":
            return None
        # 불필요 필드 제거
        keep = {
            "corp_name", "corp_name_eng", "stock_name", "stock_code",
            "ceo_nm", "corp_cls", "jurir_no", "bizr_no", "adres",
            "hm_url", "ir_url", "phn_no", "fax_no",
            "induty_code", "est_dt", "acc_mt",
        }
        return {k: v for k, v in data.items() if k in keep and v}
    except Exception:
        return None


def extract_sheet1_raw_sections(content):
    """시트1 회사의 개요 raw 추출 — 회사개요 + 주주현황 + 직원현황.

    반환: {
        "company_overview": str (1. 회사의 개요 본문),
        "shareholders": str (VII. 주주에 관한 사항 — 최대주주 위주),
        "employees": str (직원 등의 현황 표 — 임원 표 건너뛰고 직원 표 위주),
    } 또는 None
    """
    title_pat = re.compile(r"<TITLE[^>]*>(.*?)</TITLE>", re.IGNORECASE | re.DOTALL)
    titles = list(title_pat.finditer(content))
    if not titles:
        return None

    def _section_after(label_kw, max_size=8000):
        """TITLE에 label_kw 포함된 섹션의 lines 텍스트 (다음 TITLE까지)."""
        kw_clean = label_kw.replace(" ", "")
        for i, m in enumerate(titles):
            t = re.sub(r"<[^>]+>", "", m.group(1)).strip().replace(" ", "")
            if kw_clean in t:
                end = titles[i + 1].start() if i + 1 < len(titles) else m.start() + 50000
                lines = _section_text(content, m.start(), end)
                txt = "\n".join(lines)
                if len(txt) > max_size:
                    return (txt[:max_size]
                            + f"\n\n[※ 이하 원문 생략 — 전체 {len(txt)}자 중 {max_size}자만 포함]")
                return txt
        return None

    def _employees_section(max_size=5000):
        """'1. 임원 및 직원 등의 현황' 섹션에서 직원 sub-section만 잘라내 반환.
        임원 표는 인원수 추출에 무관하므로 건너뛰고, '가/나/다. 직원' 마커부터 다음
        sub-marker(또는 max_size)까지 자른다. sub-marker 못 찾으면 후반 절반을 반환.
        """
        for i, m in enumerate(titles):
            t = re.sub(r"<[^>]+>", "", m.group(1)).strip().replace(" ", "")
            if "임원및직원등의현황" not in t:
                continue
            end = titles[i + 1].start() if i + 1 < len(titles) else m.start() + 200000
            lines = _section_text(content, m.start(), end)
            emp_pat = re.compile(r"^[가-하]\.\s*직원")
            emp_idx = None
            for j, l in enumerate(lines):
                if emp_pat.match(l):
                    emp_idx = j
                    break
            if emp_idx is None:
                # 직원 sub-marker 없으면 후반 절반 반환 (임원 표 회피)
                emp_idx = len(lines) // 2
            # 다음 sub-marker (가/나/다 + . 영문이 아닌 어떤 한글) 직전까지
            next_idx = len(lines)
            sub_pat = re.compile(r"^[가-하]\.\s")
            for j in range(emp_idx + 1, len(lines)):
                if sub_pat.match(lines[j]):
                    next_idx = j
                    break
            txt = "\n".join(lines[emp_idx:next_idx])
            if len(txt) > max_size:
                return (txt[:max_size]
                        + f"\n\n[※ 이하 원문 생략 — 전체 {len(txt)}자 중 {max_size}자만 포함]")
            return txt
        return None

    # 1. 회사의 개요 (sub-section, '1.' 으로 시작) — 자본금/주소/업종 등
    overview = _section_after("1. 회사의 개요", max_size=6000)

    # 주주에 관한 사항 — 첫 부분(최대주주 + 5%이상 주주)만 캡
    shareholders = _section_after("주주에 관한 사항", max_size=5000)

    # 직원 등의 현황 — 임원 표 건너뛰고 직원 sub-section만
    employees = _employees_section(max_size=5000)

    if not (overview or shareholders or employees):
        return None

    return {
        "company_overview": overview or "",
        "shareholders": shareholders or "",
        "employees": employees or "",
    }
