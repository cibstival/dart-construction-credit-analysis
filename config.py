# -*- coding: utf-8 -*-
"""공통 설정 — API 인증키 로딩.

인증키는 소스에 하드코딩하지 않고 환경변수 또는 .env 파일에서 읽는다.
우선순위: 환경변수 > 프로젝트 루트의 .env 파일
"""
import os

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ENV_PATH = os.path.join(SCRIPT_DIR, ".env")


def _read_env_file(key):
    """.env 파일에서 key 값을 읽는다. 없으면 None."""
    if not os.path.exists(ENV_PATH):
        return None
    try:
        with open(ENV_PATH, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                if k.strip() == key:
                    return v.strip().strip('"').strip("'")
    except OSError:
        pass
    return None


def get_env(key, default=None):
    """환경변수 → .env → default 순으로 조회."""
    return os.environ.get(key) or _read_env_file(key) or default


def require_dart_api_key():
    """DART OpenAPI 인증키. 없으면 안내 후 종료."""
    key = get_env("DART_API_KEY")
    if key:
        return key
    raise SystemExit(
        "\n[설정 필요] DART OpenAPI 인증키가 없습니다.\n"
        "  1) https://opendart.fss.or.kr 에서 인증키를 발급받으세요 (무료).\n"
        "  2) .env.example 을 .env 로 복사한 뒤 DART_API_KEY=발급받은키 를 입력하세요.\n"
        "     (또는 환경변수 DART_API_KEY 로 지정)\n"
    )


DART_API_KEY = require_dart_api_key()
