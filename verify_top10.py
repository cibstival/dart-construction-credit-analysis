# -*- coding: utf-8 -*-
"""시공능력평가 상위 N개사 FnGuide 일괄 검증 드라이버.
재무데이터 없으면 생성 → EBITDA_검증.py 실행 → 요약 테이블 출력."""
import sys, os, re, subprocess, importlib.util

if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
TOP_N = int(os.environ.get("TOP_N", "10"))

def load_mod(name, path):
    spec = importlib.util.spec_from_file_location(name, os.path.join(SCRIPT_DIR, path))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m

rep = load_mod("rep", "시공사분석_보고서.py")
conv = load_mod("conv", "재무데이터_엑셀변환.py")

rankings = rep.load_shigong_rankings()[:TOP_N]
corps = conv.load_corp_codes()
env = dict(os.environ, FORCE_LATEST_PERIOD="2026_1Q")

results = []
ALIASES = {"디엘이앤씨": "DL이앤씨", "지에스건설": "GS건설",
           "에이치디씨현대산업개발": "HDC현대산업개발", "에이치엘디앤아이한라": "HL D&I"}
for rank, raw_name, *_ in rankings:
    clean = re.sub(r"[\(（]주[\)）]|주식회사|㈜", "", raw_name).strip()
    clean = ALIASES.get(clean, clean)
    try:
        matched, info = conv.find_corp_code(corps, clean)
    except Exception:
        matched, info = None, None
    name = matched or clean
    print(f"\n{'='*60}\n[{rank}위] {raw_name} → {name}", flush=True)

    # 재무데이터 확보
    has_file = any(f.startswith(name + "_재무데이터") and f.endswith(".xlsx")
                   for f in os.listdir(os.path.join(SCRIPT_DIR, "재무데이터")))
    if not has_file:
        print("  재무데이터 생성 중...", flush=True)
        p = subprocess.run([sys.executable, os.path.join(SCRIPT_DIR, "재무데이터_엑셀변환.py"), name],
                           capture_output=True, text=True, encoding="utf-8", errors="replace",
                           timeout=600, env=env, input="1\n")
        tail = "\n".join((p.stdout or "").splitlines()[-3:])
        print("  " + tail.replace("\n", "\n  "), flush=True)
        if "완료:" not in (p.stdout or ""):
            results.append((rank, name, "생성실패", "-", "-"))
            continue

    # 검증
    p = subprocess.run([sys.executable, os.path.join(SCRIPT_DIR, "EBITDA_검증.py"), name],
                       capture_output=True, text=True, encoding="utf-8", errors="replace",
                       timeout=300, env=env)
    out = p.stdout or ""
    # 연간 차이 라인
    ann = next((l.strip() for l in out.splitlines() if l.strip().startswith("④")), "-")
    # 분기 요약
    mq = re.search(r"분기 (\d+)개 중 OK (\d+) / FAIL (\d+)", out)
    q_sum = f"OK {mq.group(2)}/FAIL {mq.group(3)} (총{mq.group(1)})" if mq else "-"
    # 분기 상세 (판정 붙은 줄)
    q_rows = [l.strip() for l in out.splitlines()
              if re.match(r"^\s*20\d\d/\d\d\s", l)]
    if "종목코드를 찾을 수 없습니다" in out or "FnGuide 데이터 조회 실패" in out:
        status = "FnGuide 미커버(비상장 추정)"
    elif mq and int(mq.group(3)) == 0 and int(mq.group(2)) > 0:
        status = "PASS"
    elif mq and int(mq.group(2)) == 0 and int(mq.group(3)) == 0:
        status = "분기 미산출(N/A) — 연간만 검증"
    elif mq:
        status = "일부 FAIL"
    else:
        status = "연간만"
    results.append((rank, name, status, ann, q_sum))
    for l in q_rows:
        print("   " + l, flush=True)
    print(f"  → {status}", flush=True)

print("\n\n" + "=" * 60)
print(f"  시공능력 상위 {TOP_N}개사 FnGuide 검증 요약")
print("=" * 60)
for rank, name, status, ann, q_sum in results:
    print(f"{rank:>3}위 {name:14s} {status:22s} 분기:{q_sum}")
print("\n상세: FNGUIDE검증/<회사명>_EBITDA검증.xlsx (분기 검증 시트 포함)")
