# -*- coding: utf-8 -*-
"""
재무상태표 검증 수식 평가 회귀 테스트
- 재무데이터/*.xlsx 의 '재무상태표' 시트 검증 행을 Python에서 직접 평가
- 회사별 실패 컬럼/값 리포트
- tolerance: 절대값 1원 초과면 실패
"""
import sys, os, re, glob
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(SCRIPT_DIR, "재무데이터")
TOLERANCE = 1.0  # 원 단위

CELL_REF_RE = re.compile(r'([A-Z]+)(\d+)')
# 셀 참조 치환 후 남을 수 있는 안전한 산술 표현식만 허용 (숫자/연산자/괄호/공백/지수표기)
SAFE_EXPR_RE = re.compile(r'^[0-9eE+\-*/(). ]+$')

def eval_formula(ws, formula):
    if not isinstance(formula, str) or not formula.startswith('='):
        return None
    expr = formula[1:]
    def repl(m):
        col = column_index_from_string(m.group(1))
        row = int(m.group(2))
        v = ws.cell(row=row, column=col).value
        if v is None:
            return '0'
        if isinstance(v, (int, float)):
            return str(v)
        return '0'
    expr2 = CELL_REF_RE.sub(repl, expr).replace(',', '')
    # 이름/호출 등 임의 코드 실행 차단: 산술 문자만 허용
    if not SAFE_EXPR_RE.match(expr2):
        return None
    try:
        return eval(expr2, {"__builtins__": {}}, {})
    except Exception:
        return None

def find_verification_rows(ws):
    """검증 섹션의 모든 수식 행 (label, row)."""
    rows = []
    in_section = False
    for r in range(1, ws.max_row + 1):
        label = ws.cell(row=r, column=2).value
        if not label:
            continue
        s = str(label)
        if '[검증' in s:
            in_section = True
            continue
        if in_section:
            rows.append((s, r))
    return rows

def check_file(path):
    wb = load_workbook(path, data_only=False)
    if '재무상태표' not in wb.sheetnames:
        return None
    ws = wb['재무상태표']
    headers = [ws.cell(row=1, column=c).value for c in range(3, ws.max_column + 1)]
    vrows = find_verification_rows(ws)
    fails = []  # (label, period, value)
    for label, r in vrows:
        for c in range(3, ws.max_column + 1):
            formula = ws.cell(row=r, column=c).value
            val = eval_formula(ws, formula)
            if isinstance(val, (int, float)) and abs(val) > TOLERANCE:
                period = headers[c - 3]
                fails.append((label, period, val))
    wb.close()
    return fails

def main():
    targets = sorted(glob.glob(os.path.join(DATA_DIR, "*.xlsx")))
    targets = [t for t in targets if "~$" not in os.path.basename(t)]
    total_companies = 0
    pass_companies = 0
    fail_details = []
    for path in targets:
        name = os.path.basename(path).replace("_재무데이터_2022_2025.xlsx", "")
        fails = check_file(path)
        if fails is None:
            print(f"  [SKIP] {name}: 재무상태표 시트 없음")
            continue
        total_companies += 1
        if not fails:
            pass_companies += 1
            print(f"  [PASS] {name}")
        else:
            print(f"  [FAIL] {name}: {len(fails)}건")
            fail_details.append((name, fails))
    print()
    print(f"결과: {pass_companies}/{total_companies} 통과")
    if fail_details:
        print()
        print("=" * 80)
        print("실패 상세")
        print("=" * 80)
        for name, fails in fail_details:
            print(f"\n[{name}]")
            by_label = {}
            for label, period, val in fails:
                by_label.setdefault(label, []).append((period, val))
            for label, lst in by_label.items():
                print(f"  {label}")
                for period, val in lst:
                    print(f"    {period}: {val:,.0f}")
    return 0 if not fail_details else 1

if __name__ == "__main__":
    sys.exit(main())
