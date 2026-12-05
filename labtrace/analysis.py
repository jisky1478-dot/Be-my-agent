"""결과 객체 계산(결정적, 검증 가능한 코드). 언어모델 없음.

평균 정의(고정): 각 배치 내 측정값을 평균 → 배치 평균들에 동일 가중치로 평균.
배치 간 SD: 배치 평균들의 표본 표준편차(ddof=1). 독립 배치 < 2 이면 '추정 불가'(None) — 0이 아니다.
유의성 검정·효과 크기·표본수 권고는 계산하지 않는다.
"""
from __future__ import annotations

import statistics

from .dataset import BLOCKING, ISSUE_TEXT

MEAN_DEFINITION = "각 배치 내 측정값을 평균한 뒤, 배치 평균들에 동일 가중치를 두어 평균"


def _r(x):
    return None if x is None else round(x, 6)


def compute(rows: list[dict], design: dict, meta: dict) -> dict:
    included = [r for r in rows if r["status"] == "included"]
    held = [r for r in rows if r["status"] == "held_out"]
    excluded = [r for r in rows if r["status"] == "excluded"]
    order = []
    for g in design.get("groups", []) + [r["formulation"] for r in included]:
        if g and g not in order:
            order.append(g)
    groups = {}
    for g in order:
        g_rows = [r for r in included if r["formulation"] == g]
        g_all = [r for r in rows if r["formulation"] == g]
        batches = {}
        for r in sorted(g_rows, key=lambda r: (r["batch_id"], r["row_ref"])):
            batches.setdefault(r["batch_id"], []).append(r)
        bmeans = {b: _r(statistics.fmean(x["value_num"] for x in rs)) for b, rs in sorted(batches.items())}
        n_b = len(bmeans)
        sd = _r(statistics.stdev(bmeans.values())) if n_b >= 2 else None
        groups[g] = {
            "n_meas": len(g_rows),
            "n_batches": n_b,
            "batches": {b: {"n": len(rs), "mean": bmeans[b], "rows": [x["row_ref"] for x in rs]}
                        for b, rs in sorted(batches.items())},
            "batch_means": bmeans,
            "mean": _r(statistics.fmean(bmeans.values())) if n_b else None,
            "between_sd": sd,
            "between_sd_status": "estimated" if sd is not None else (
                "not_estimable" if n_b == 1 else "no_data"),
            "unit": sorted({r["unit"] for r in g_rows}),
            "points": [{"row_ref": r["row_ref"], "batch_id": r["batch_id"], "value": r["value_num"]}
                       for r in sorted(g_rows, key=lambda r: r["row_ref"])],
            # 근거(basis): 이 그룹 수치에 쓰인 행·배치·값·단위·상태·제외 사유 (영향 추적용)
            "basis": sorted([[r["row_ref"], r["batch_id"], r["value_num"], r["unit"], r["status"],
                              (r.get("exclusion") or {}).get("reason")] for r in g_all],
                            key=lambda x: str(x[0])),
        }
    return {
        "meta": meta,
        "mean_definition": MEAN_DEFINITION,
        "response": design.get("response", {}),
        "experimental_unit": design.get("experimental_unit") or None,
        "groups": groups,
        "held_out": [{"row_ref": r["row_ref"], "line": r["line"],
                      "issues": [ISSUE_TEXT[i] for i in r["issues"] if i in BLOCKING]} for r in held],
        "excluded": [{"row_ref": r["row_ref"], **r["exclusion"]} for r in excluded],
        "notes": [{"row_ref": r["row_ref"], "note": ISSUE_TEXT["duplicate_candidate"]}
                  for r in rows if "duplicate_candidate" in r["issues"]],
        "corrections": [{"row_ref": r["row_ref"], **c} for r in rows for c in r["changes"]],
        "blocking_count": len(held),
        "complete": len(held) == 0 and bool(groups) and all(v["n_meas"] for v in groups.values()),
    }


def flatten(result: dict, design: dict, schedule: list) -> dict:
    """영향 추적용 키-값 평탄화. 그룹 키는 '값'과 '근거'를 함께 가진다."""
    flat, basis = {}, {}
    flat["design.question"] = design.get("question")
    flat["design.groups"] = design.get("groups")
    flat["design.response"] = design.get("response")
    flat["design.planned_batches"] = design.get("planned_batches")
    flat["design.experimental_unit"] = design.get("experimental_unit")
    flat["schedule"] = schedule
    flat["mean_definition"] = result["mean_definition"] if result else None
    if result:
        flat["data.held_out"] = result["held_out"]
        flat["data.excluded"] = result["excluded"]
        flat["data.notes"] = result["notes"]
        flat["data.corrections"] = result["corrections"]
        for g, v in result["groups"].items():
            for k in ("mean", "n_meas", "n_batches", "batch_means", "between_sd", "unit"):
                flat[f"{g}.{k}"] = v[k]
                basis[f"{g}.{k}"] = v["basis"]
    return {"values": flat, "basis": basis}
