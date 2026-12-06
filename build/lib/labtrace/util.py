"""공통 도구: 시간(Asia/Seoul), 해시, 정규화된 JSON."""
from __future__ import annotations

import hashlib
import json
import os
from datetime import date, datetime, timedelta, timezone

try:  # Windows에는 시스템 시간대 DB가 없어 tzdata 패키지 없이는 실패할 수 있다.
    from zoneinfo import ZoneInfo
    TZ = ZoneInfo("Asia/Seoul")
except Exception:  # 한국은 서머타임이 없으므로 고정 UTC+9로 대체해도 시각이 같다.
    TZ = timezone(timedelta(hours=9), "KST")


def now() -> datetime:
    """현재 시각. LABTRACE_NOW(ISO)로 고정 가능(데모·테스트 재현용)."""
    fixed = os.environ.get("LABTRACE_NOW")
    if fixed:
        dt = datetime.fromisoformat(fixed)
        return dt if dt.tzinfo else dt.replace(tzinfo=TZ)
    return datetime.now(TZ).replace(microsecond=0)


def now_iso() -> str:
    return now().isoformat()


def today() -> date:
    return now().date()


def sha256_bytes(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


def sha256_file(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def cjson(obj) -> str:
    """정규화 JSON(키 정렬): 해시·비교용."""
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def sha256_obj(obj) -> str:
    return sha256_bytes(cjson(obj).encode("utf-8"))


def fmt_num(x, digits: int = 1) -> str:
    if x is None:
        return "—"
    return f"{x:.{digits}f}"
