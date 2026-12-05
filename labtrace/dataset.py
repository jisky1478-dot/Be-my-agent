"""CSV 읽기 → 정제 규칙 적용 → 행 단위 상태와 이슈 표시.

원칙: 단위 불명·결측·배치 불명·중복 ID는 '표시'하고 분석에서 '보류'한다.
임의 변환·대치·제외는 하지 않는다. 바꾸려면 연구자가 사유와 함께 규칙(정정/제외)을 남겨야 한다.
"""
from __future__ import annotations

import csv
import io
from collections import Counter

REQUIRED_COLS = ["measurement_id", "formulation", "batch_id", "value", "unit"]
ALLOWED_UNITS = {"N"}  # 기본값. 실제로는 설계 카드의 반응변수 단위만 허용. 단위 환산은 하지 않는다.

ISSUE_TEXT = {
    "missing_unit": "단위 없음",
    "unknown_unit": "허용되지 않은 단위",
    "missing_value": "측정값 결측(빈칸)",
    "non_numeric": "측정값이 숫자가 아님",
    "missing_batch": "제조 배치 ID 불명",
    "missing_formulation": "배합 불명",
    "duplicate_id": "측정 ID 중복",
    "duplicate_candidate": "중복 후보(같은 배합·배치·값·단위)",
}
BLOCKING = {"missing_unit", "unknown_unit", "missing_value", "non_numeric", "missing_batch",
            "missing_formulation", "duplicate_id"}


class FormatError(Exception):
    pass


def parse_csv(text: str) -> list[dict]:
    reader = csv.reader(io.StringIO(text))
    try:
        header = [h.strip() for h in next(reader)]
    except StopIteration:
        raise FormatError("빈 파일")
    if header != REQUIRED_COLS:
        raise FormatError(f"지원 형식 아님. 헤더는 정확히 {','.join(REQUIRED_COLS)} 이어야 함 (현재: {','.join(header)})")
    rows = []
    for i, rec in enumerate(reader, start=2):
        if not any(c.strip() for c in rec):
            continue
        rec = (rec + [""] * 5)[:5]
        d = {k: (v.strip() or None) for k, v in zip(REQUIRED_COLS, rec)}
        d["line"] = i
        rows.append(d)
    ids = Counter(r["measurement_id"] for r in rows)
    for r in rows:
        mid = r["measurement_id"] or f"(ID없음)"
        r["row_ref"] = mid if ids[r["measurement_id"]] == 1 and r["measurement_id"] else f"{mid}@L{r['line']}"
    return rows


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def apply_rules(raw_rows: list[dict], rules: dict, allowed_units: set | None = None) -> list[dict]:
    """원본 행 + 규칙 → 정제 행(파생본). 원본 리스트는 변경하지 않는다."""
    allowed_units = allowed_units or ALLOWED_UNITS
    corrections = rules.get("corrections", [])
    exclusions = {e["row_ref"]: e for e in rules.get("exclusions", [])}
    known = {r["row_ref"] for r in raw_rows}
    for c in corrections:
        if c["row_ref"] not in known:
            raise ValueError(f"정정 대상 행 없음: {c['row_ref']}")
    for ref in exclusions:
        if ref not in known:
            raise ValueError(f"제외 대상 행 없음: {ref}")
    id_counts = Counter(r["measurement_id"] for r in raw_rows)
    out = []
    for r in raw_rows:
        row = {k: r[k] for k in ("row_ref", "line", "measurement_id", "formulation", "batch_id", "value", "unit")}
        changes = []
        for c in corrections:
            if c["row_ref"] == r["row_ref"]:
                changes.append({"field": c["field"], "from": row[c["field"]], "to": c["to"],
                                "reason": c["reason"], "by": c["by"]})
                row[c["field"]] = c["to"]
        row["changes"] = changes
        issues = []
        if not row["unit"]:
            issues.append("missing_unit")
        elif row["unit"] not in allowed_units:
            issues.append("unknown_unit")
        if row["value"] is None:
            issues.append("missing_value")
        elif _num(row["value"]) is None:
            issues.append("non_numeric")
        if not row["batch_id"]:
            issues.append("missing_batch")
        if not row["formulation"]:
            issues.append("missing_formulation")
        if row["measurement_id"] and id_counts[row["measurement_id"]] > 1:
            issues.append("duplicate_id")
        row["value_num"] = _num(row["value"])
        row["issues"] = issues
        if row["row_ref"] in exclusions:
            e = exclusions[row["row_ref"]]
            row["status"] = "excluded"
            row["exclusion"] = {"reason": e["reason"], "by": e["by"]}
        elif any(i in BLOCKING for i in issues):
            row["status"] = "held_out"   # 분석 미포함 + 승인 차단 (조용한 포함도, 조용한 제외도 아님)
        else:
            row["status"] = "included"
        out.append(row)
    # 중복 후보: 비차단 경고. 포함은 유지하고 표시만.
    sig = Counter((r["formulation"], r["batch_id"], r["value_num"], r["unit"]) for r in out if r["status"] == "included")
    for r in out:
        if r["status"] == "included" and sig[(r["formulation"], r["batch_id"], r["value_num"], r["unit"])] > 1:
            r["issues"].append("duplicate_candidate")
    return out
